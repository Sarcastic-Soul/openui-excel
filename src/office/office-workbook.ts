/**
 * The WorkbookPort over Office.js (Excel JavaScript API).
 *
 * One `apply(ops)` is one `Excel.run`. Inside it the writes are synced in slices cut by an
 * estimated request size (slices.ts), because Excel on the web refuses requests over 5 MB;
 * columns of cells with the same format are written as one range. Our own writes run with
 * `context.runtime.enableEvents = false`, so only the user's edits come back; events are turned
 * on again in a separate request even when the batch fails, and the watched input cells are read
 * back afterwards so a value typed during the batch is not lost. Big batches suspend screen
 * updating for each write slice.
 *
 * Sheets are tracked by id: if the user renames "OpenUI", the add-in keeps writing to it.
 *
 * Requirement sets: ExcelApi 1.9 at least (collection events, indentLevel, screen updating).
 * Used when present: 1.10 (single-click events for button cells), 1.13 (Table.resize), 1.16
 * (the IMAGE function era; older builds get a link instead), 1.18 (cell checkboxes; older builds
 * get a TRUE/FALSE dropdown).
 */
import { cellAddress, excelRef, parseCell, parseRange } from "../sheet/address";
import { excelValue } from "../sheet/coercion";
import { BYTE_BUDGET, estimateBytes, groupRuns, sliceRuns } from "./slices";
import type {
  CellEdit,
  CellFormat,
  CellSelection,
  CellSpec,
  CellValue,
  ChartSpec,
  SheetOp,
  ValidationSpec,
  WorkbookPort,
} from "../sheet/types";

const PX_TO_PT = 0.75;
const DEFAULT_COL_PT = 48;
const DEFAULT_ROW_PT = 15;
/** Batches with more cells than this suspend screen updating. */
const BIG_BATCH = 200;
/** Estimated bytes for ops other than cells (merge, validation, table, chart...). */
const OP_BYTES = 2_000;

const supports = (version: string) => Office.context.requirements.isSetSupported("ExcelApi", version);

/** 'Sheet name'!$A$1:$B$2 or Sheet!$A$1 -> { sheet, address } */
function splitRef(ref: string): { sheet: string; address: string } {
  const m = /^=?(?:'((?:[^']|'')+)'|([^'!]+))!(.+)$/.exec(ref);
  if (!m) throw new Error(`not a sheet reference: ${ref}`);
  return { sheet: (m[1] ?? m[2]).replace(/''/g, "'"), address: m[3].replace(/\$/g, "") };
}

export { groupRuns } from "./slices";

export class OfficeWorkbook implements WorkbookPort {
  private queue: Promise<void> = Promise.resolve();
  private editListeners = new Set<(edits: CellEdit[]) => void>();
  private selectListeners = new Set<(selection: CellSelection) => void>();
  private clickListeners = new Set<(selection: CellSelection) => void>();
  /** Worksheet id -> our sheet name (stays right when the user renames the sheet). */
  private sheetNames = new Map<string, string>();
  /** Our sheet name -> worksheet id. */
  private ids = new Map<string, string>();
  /** Values our own writes put in cells, by "sheet!address" (to spot edits made meanwhile). */
  private written = new Map<string, unknown>();
  private watched = new Map<string, string[]>();
  private readonly checkboxes = supports("1.18");
  private readonly tableResize = supports("1.13");
  private readonly imageFunction = supports("1.16");
  private defaultFont = "Calibri";
  /** Errors from the last batch, for the task pane. */
  lastErrors: string[] = [];

  /** Present only where Excel sends single-click events (ExcelApi 1.10). */
  readonly onClick?: (listener: (selection: CellSelection) => void) => () => void;

  constructor() {
    if (supports("1.10")) {
      this.onClick = (listener) => {
        this.clickListeners.add(listener);
        return () => void this.clickListeners.delete(listener);
      };
    }
  }

  /** Listen for the user's edits, selections and clicks on every sheet. */
  async start(): Promise<void> {
    await Excel.run(async (context) => {
      const sheets = context.workbook.worksheets;
      sheets.onChanged.add((e) => this.changed(e));
      sheets.onSelectionChanged.add((e) => this.selected(e));
      if (this.onClick) sheets.onSingleClicked.add((e) => this.clicked(e));
      const normal = context.workbook.styles.getItem("Normal").load("font/name");
      await context.sync();
      this.defaultFont = normal.font.name || this.defaultFont;
    });
  }

  onEdit(listener: (edits: CellEdit[]) => void) {
    this.editListeners.add(listener);
    return () => void this.editListeners.delete(listener);
  }

  onSelect(listener: (selection: CellSelection) => void) {
    this.selectListeners.add(listener);
    return () => void this.selectListeners.delete(listener);
  }

  async select(sheet: string, address: string): Promise<void> {
    await Excel.run(async (context) => {
      context.runtime.enableEvents = false;
      context.workbook.worksheets.getItem(sheet).getRange(address).select();
      await context.sync();
      context.runtime.enableEvents = true;
      await context.sync();
    }).catch(() => {});
  }

  watch(sheet: string, addresses: string[]): void {
    this.watched.set(sheet, addresses);
  }

  apply(ops: SheetOp[]): Promise<void> {
    const run = async () => {
      this.lastErrors = [];
      try {
        await this.run(ops);
      } catch (error) {
        // One bad op fails its sync. Apply the batch again op by op and skip what fails.
        for (const op of ops) {
          try {
            await this.run([op]);
          } catch (e) {
            this.lastErrors.push(`${op.op}: ${e instanceof Error ? e.message : String(e)}`);
          }
        }
        console.warn("OpenUI: batch failed, applied op by op", error, this.lastErrors);
      }
      await this.reconcile();
    };
    this.queue = this.queue.then(run, run);
    return this.queue;
  }

  // ─── Events ───

  private async sheetName(context: Excel.RequestContext, id: string): Promise<string> {
    // Our own sheets map by id, whatever the user renamed them to.
    let name = this.sheetNames.get(id);
    if (!name) {
      const sheet = context.workbook.worksheets.getItem(id).load("name");
      await context.sync();
      // Not cached: a sheet that is not ours may be renamed, or renamed to one of our names.
      return sheet.name;
    }
    return name;
  }

  private async changed(e: Excel.WorksheetChangedEventArgs): Promise<void> {
    if (e.changeType !== Excel.DataChangeType.rangeEdited) return;
    await Excel.run(async (context) => {
      const sheet = await this.sheetName(context, e.worksheetId);
      const range = context.workbook.worksheets.getItem(e.worksheetId).getRange(e.address).load(["values", "rowIndex", "columnIndex"]);
      await context.sync();
      const edits: CellEdit[] = [];
      range.values.forEach((row, i) =>
        row.forEach((value, j) => {
          edits.push({ sheet, address: cellAddress(range.columnIndex + j, range.rowIndex + i), value: value as CellValue });
        }),
      );
      for (const l of this.editListeners) l(edits);
    }).catch((err) => console.warn("OpenUI: could not read an edit", err));
  }

  private async selected(e: Excel.WorksheetSelectionChangedEventArgs): Promise<void> {
    await Excel.run(async (context) => {
      const sheet = await this.sheetName(context, e.worksheetId);
      for (const l of this.selectListeners) l({ sheet, address: e.address.split(":")[0] });
    }).catch(() => {});
  }

  private async clicked(e: Excel.WorksheetSingleClickedEventArgs): Promise<void> {
    await Excel.run(async (context) => {
      const sheet = await this.sheetName(context, e.worksheetId);
      for (const l of this.clickListeners) l({ sheet, address: e.address.split(":")[0] });
    }).catch(() => {});
  }

  // ─── Applying ops ───

  private async run(ops: SheetOp[]): Promise<void> {
    try {
      await this.write(ops);
    } finally {
      // Events back on in a request of its own, so a failed batch cannot leave them off.
      await Excel.run(async (context) => {
        context.runtime.enableEvents = true;
        await context.sync();
      }).catch((e) => console.warn("OpenUI: could not turn events back on", e));
    }
  }

  /** Values typed into watched input cells while events were off come back as edits. */
  private async reconcile(): Promise<void> {
    const watched = [...this.watched].filter(([, a]) => a.length);
    if (!watched.length) return;
    await Excel.run(async (context) => {
      const reads: { sheet: string; address: string; range: Excel.Range }[] = [];
      for (const [sheet, addresses] of watched) {
        const id = this.ids.get(sheet);
        const ws = context.workbook.worksheets.getItemOrNullObject(id ?? sheet);
        for (const address of addresses) {
          if (!this.written.has(`${sheet}!${address}`)) continue;
          reads.push({ sheet, address, range: ws.getRange(address).load("values") });
        }
      }
      if (!reads.length) return;
      await context.sync();
      const edits: CellEdit[] = [];
      for (const { sheet, address, range } of reads) {
        const now = range.values?.[0]?.[0];
        const key = `${sheet}!${address}`;
        if (String(now ?? "") !== String(this.written.get(key) ?? "")) {
          this.written.set(key, now);
          edits.push({ sheet, address, value: now as CellValue });
        }
      }
      if (edits.length) for (const l of this.editListeners) l(edits);
    }).catch(() => {});
  }

  private async write(ops: SheetOp[]): Promise<void> {
    await Excel.run(async (context) => {
      context.runtime.enableEvents = false;
      const book = context.workbook;
      const cellCount = ops.reduce((n, o) => n + (o.op === "cells" ? o.cells.length : 0), 0);
      const big = cellCount > BIG_BATCH;

      const touched = new Set(ops.filter((o) => o.op !== "name").map((o) => (o as { sheet: string }).sheet));
      for (const o of ops) if (o.op === "chart" && o.spec) touched.add(o.spec.dataSheet);

      // Read what exists: sheets (by id when we know it), their tables and charts, the names.
      const byId = new Map<string, Excel.Worksheet>();
      const byName = new Map<string, Excel.Worksheet>();
      for (const name of touched) {
        const id = this.ids.get(name);
        if (id) byId.set(name, book.worksheets.getItemOrNullObject(id).load("id,name"));
        byName.set(name, book.worksheets.getItemOrNullObject(name).load("id,name"));
      }
      const names = book.names.load("items/name,items/formula");
      const tablesOf = new Map<string, Excel.TableCollection>();
      const chartsOf = new Map<string, Excel.ChartCollection>();
      await context.sync();
      const sheets = new Map<string, Excel.Worksheet>();
      for (const name of touched) {
        const known = byId.get(name);
        const named = byName.get(name)!;
        const sheet = known && !known.isNullObject ? known : !named.isNullObject ? named : book.worksheets.add(name);
        sheet.load("id,name");
        sheets.set(name, sheet);
        tablesOf.set(name, sheet.tables.load("items/name"));
        chartsOf.set(name, sheet.charts.load("items/name"));
      }
      const tableRanges = new Map<string, Excel.Range>();
      await context.sync();
      // The current name of each of our sheets (the user may have renamed it).
      const actual = new Map<string, string>();
      for (const [name, sheet] of sheets) {
        this.ids.set(name, sheet.id);
        this.sheetNames.set(sheet.id, name);
        actual.set(name, sheet.name);
      }
      for (const tables of tablesOf.values()) for (const t of tables.items) tableRanges.set(t.name, t.getRange().load("address"));
      await context.sync();

      /** A reference written with our sheet name, pointed at the sheet's current name. */
      const realRef = (ref: string) => {
        try {
          const { sheet: s } = splitRef(ref);
          const now = actual.get(s);
          if (!now || now === s) return ref;
          return ref.replace(/^(=?)(?:'(?:[^']|'')+'|[^'!]+)!/, `$1'${now.replace(/'/g, "''")}'!`);
        } catch {
          return ref;
        }
      };
      // Excel returns =OpenUI!$C$5 where we write ='OpenUI'!$C$5: compare normalized.
      const existingNames = new Map(names.items.map((n) => [n.name, excelRef(n.formula)]));
      const sheet = (name: string) => sheets.get(name)!;
      const rangeOf = (ref: string) => {
        const { sheet: s, address } = splitRef(ref);
        return (sheets.get(s) ?? book.worksheets.getItem(s)).getRange(address);
      };
      const smooth: { sheet: string; name: string }[] = [];
      const written: [string, unknown][] = [];
      // Writes start here: suspend screen updating for this request (it lasts until a sync).
      if (big) context.application.suspendScreenUpdatingUntilNextSync();
      let pending = 0;
      const maybeSync = async (bytes: number) => {
        pending += bytes;
        if (pending >= BYTE_BUDGET) {
          pending = 0;
          await context.sync();
          if (big) context.application.suspendScreenUpdatingUntilNextSync();
        }
      };

      for (const op of ops) {
        switch (op.op) {
          case "sheet": {
            const s = sheet(op.sheet);
            if (op.reset) {
              this.reset(s, tablesOf.get(op.sheet)!, chartsOf.get(op.sheet)!, actual.get(op.sheet) ?? op.sheet, existingNames, book);
            }
            s.showGridlines = op.gridlines;
            if (op.tabColor) s.tabColor = op.tabColor;
            // Only the UI sheet asks to be active; resetting the data sheet must not steal focus.
            if (op.activate) s.activate();
            break;
          }
          case "cells": {
            const ws = sheet(op.sheet);
            for (const slice of sliceRuns(groupRuns(op.cells))) {
              for (const run of slice) {
                if (run.rows === 1) this.writeCell(ws.getRange(run.address), run.specs[0]);
                else this.writeRun(ws, run.address, run.specs);
                const start = parseCell(run.address);
                run.specs.forEach((spec, i) => written.push([`${op.sheet}!${cellAddress(start.col, start.row + i)}`, spec?.value ?? null]));
                await maybeSync(estimateBytes(run));
              }
            }
            break;
          }
          case "merge":
            sheet(op.sheet).getRange(op.range).merge(false);
            break;
          case "unmerge":
            sheet(op.sheet).getRange(op.range).unmerge();
            break;
          case "columnWidth":
            sheet(op.sheet).getRangeByIndexes(0, op.col, 1, 1).format.columnWidth = op.width === null ? DEFAULT_COL_PT : op.width * PX_TO_PT;
            break;
          case "rowHeight":
            sheet(op.sheet).getRangeByIndexes(op.row, 0, 1, 1).format.rowHeight = op.height === null ? DEFAULT_ROW_PT : op.height * PX_TO_PT;
            break;
          case "validation": {
            const spec = op.spec?.rule.kind === "list" && op.spec.rule.source.startsWith("=")
              ? { ...op.spec, rule: { ...op.spec.rule, source: realRef(op.spec.rule.source) } }
              : op.spec;
            const tl = parseRange(op.range);
            writeValidation(sheet(op.sheet).getRange(op.range), spec, cellAddress(tl.col, tl.row));
            break;
          }
          case "checkbox": {
            const range = sheet(op.sheet).getRange(op.range);
            if (this.checkboxes) range.control = { type: op.on ? Excel.CellControlType.checkbox : Excel.CellControlType.empty };
            else writeValidation(range, op.on ? { rule: { kind: "list", source: "TRUE,FALSE", items: ["TRUE", "FALSE"] } } : null);
            break;
          }
          case "table": {
            const tables = tablesOf.get(op.sheet)!;
            const existing = tables.items.find((t) => t.name === op.name);
            const current = tableRanges.get(op.name)?.address.replace(/^.*!/, "");
            if (!op.spec) {
              // Table.delete() would take the cells with it; keep them and drop the table look.
              if (existing) {
                existing.convertToRange();
                if (current) sheet(op.sheet).getRange(current).clear(Excel.ClearApplyTo.formats);
                tables.items.splice(tables.items.indexOf(existing), 1);
              }
              break;
            }
            const wanted = parseRange(op.spec.range);
            if (existing && current === op.spec.range) {
              existing.style = op.spec.style;
            } else if (existing && this.tableResize && current && sameTopLeftAndWidth(parseRange(current), wanted)) {
              existing.resize(op.spec.range);
              existing.style = op.spec.style;
            } else {
              if (existing) {
                existing.convertToRange();
                if (current) sheet(op.sheet).getRange(current).clear(Excel.ClearApplyTo.formats);
              }
              const table = sheet(op.sheet).tables.add(op.spec.range, true);
              table.name = op.name;
              table.style = op.spec.style;
            }
            break;
          }
          case "chart": {
            const charts = chartsOf.get(op.sheet)!;
            const existing = charts.items.find((c) => c.name === op.name);
            if (!op.spec) {
              existing?.delete();
              break;
            }
            const spec = op.spec;
            let chart: Excel.Chart;
            if (existing && spec.kind !== "XYScatter" && spec.source) {
              chart = existing;
              chart.chartType = spec.kind as Excel.ChartType;
              chart.setData(rangeOf(spec.source), Excel.ChartSeriesBy.columns);
            } else {
              existing?.delete();
              chart = this.addChart(sheet(op.sheet), spec, rangeOf);
              chart.name = op.name;
            }
            const anchor = parseRange(spec.anchor);
            chart.setPosition(cellAddress(anchor.col, anchor.row), cellAddress(anchor.col2, anchor.row2));
            chart.title.visible = false;
            chart.legend.visible = spec.legend;
            if (spec.legend) chart.legend.position = Excel.ChartLegendPosition.bottom;
            if (spec.kind !== "Pie" && spec.kind !== "Doughnut" && spec.kind !== "Radar") {
              const { categoryAxis, valueAxis } = chart.axes;
              categoryAxis.title.text = spec.xTitle ?? "";
              categoryAxis.title.visible = !!spec.xTitle;
              valueAxis.title.text = spec.yTitle ?? "";
              valueAxis.title.visible = !!spec.yTitle;
            }
            if (spec.smooth) smooth.push({ sheet: op.sheet, name: op.name });
            break;
          }
          case "name": {
            const had = existingNames.get(op.name);
            const want = op.ref ? excelRef(realRef(op.ref)) : null;
            if (had !== undefined) {
              if (want && had === want) break;
              book.names.getItem(op.name).delete();
              existingNames.delete(op.name);
            }
            if (want) {
              book.names.add(op.name, want);
              existingNames.set(op.name, want);
            }
            break;
          }
        }
        if (op.op !== "cells") await maybeSync(OP_BYTES);
      }
      await context.sync();
      for (const [key, value] of written) this.written.set(key, value);

      if (smooth.length) {
        const series = smooth.map((s) => sheet(s.sheet).charts.getItem(s.name).series.load("items"));
        await context.sync();
        for (const list of series) for (const s of list.items) s.smooth = true;
      }
      context.runtime.enableEvents = true;
      await context.sync();
    });
  }

  /** Wipe a sheet we own: tables, charts, the names pointing at it, merges, contents and formats. */
  private reset(
    sheet: Excel.Worksheet,
    tables: Excel.TableCollection,
    charts: Excel.ChartCollection,
    sheetName: string,
    names: Map<string, string>,
    book: Excel.Workbook,
  ) {
    for (const t of tables.items) t.delete();
    tables.items.length = 0;
    for (const c of charts.items) c.delete();
    charts.items.length = 0;
    for (const [name, formula] of [...names]) {
      // Names on this sheet, and names whose cells were deleted (#REF!).
      let target: string | null = null;
      try {
        target = splitRef(formula).sheet;
      } catch {
        target = null;
      }
      if (target === sheetName || formula.includes("#REF!")) {
        book.names.getItem(name).delete();
        names.delete(name);
      }
    }
    const all = sheet.getRange();
    all.unmerge();
    all.dataValidation.clear();
    if (this.checkboxes) all.control = { type: Excel.CellControlType.empty };
    all.clear(Excel.ClearApplyTo.all);
    all.format.rowHeight = DEFAULT_ROW_PT;
    all.format.columnWidth = DEFAULT_COL_PT;
  }

  private addChart(sheet: Excel.Worksheet, spec: ChartSpec, rangeOf: (ref: string) => Excel.Range): Excel.Chart {
    if (spec.kind !== "XYScatter" || !spec.series.length) {
      return sheet.charts.add(spec.kind as Excel.ChartType, rangeOf(spec.source ?? spec.series[0].values), Excel.ChartSeriesBy.columns);
    }
    // Scatter: start from the first series' x and y columns, then add the others one by one.
    const [first, ...rest] = spec.series;
    const chart = sheet.charts.add(Excel.ChartType.xyscatter, rangeOf(first.xValues!).getBoundingRect(rangeOf(first.values)), Excel.ChartSeriesBy.columns);
    chart.series.getItemAt(0).name = first.name;
    for (const s of rest) {
      const series = chart.series.add(s.name);
      series.setXAxisValues(rangeOf(s.xValues!));
      series.setValues(rangeOf(s.values));
    }
    return chart;
  }

  /** Write one cell: format first (so the number format applies before Excel reads the value). */
  private writeCell(range: Excel.Range, spec: CellSpec | null): void {
    if (spec === null) {
      range.clear(Excel.ClearApplyTo.contents);
      range.clear(Excel.ClearApplyTo.formats);
      return;
    }
    this.applyFormat(range, spec.format ?? {}, [[spec.format?.numberFormat ?? "General"]]);
    const image = /^=IMAGE\("((?:[^"]|"")*)"/i.exec(spec.formula ?? "");
    if (image && !this.imageFunction) {
      // Excel before IMAGE(): a link to the picture instead.
      const url = image[1].replace(/""/g, '"');
      range.values = [[String(spec.value || "Image")]];
      range.hyperlink = { address: url, textToDisplay: String(spec.value || "Image") };
      return;
    }
    if (spec.formula) range.formulas = [[spec.formula]];
    else range.values = [[excelValue(spec.value, spec.format?.numberFormat)]];
    if (spec.link) range.hyperlink = { address: spec.link, textToDisplay: String(spec.value ?? spec.link) };
  }

  /** Write a column run of cells that share one format: one format call, one 2D values array. */
  private writeRun(ws: Excel.Worksheet, address: string, specs: (CellSpec | null)[]): void {
    const start = parseCell(address);
    const range = ws.getRangeByIndexes(start.row, start.col, specs.length, 1);
    if (specs[0] === null) {
      range.clear(Excel.ClearApplyTo.contents);
      range.clear(Excel.ClearApplyTo.formats);
      return;
    }
    const format = specs[0].format ?? {};
    this.applyFormat(range, format, specs.map(() => [format.numberFormat ?? "General"]));
    range.values = specs.map((s) => [excelValue(s?.value, format.numberFormat)]);
  }

  private applyFormat(range: Excel.Range, f: CellFormat, numberFormat: string[][]): void {
    // Number format before values: text that looks like a number or date stays text ("@").
    range.numberFormat = numberFormat;
    const fmt = range.format;
    fmt.font.name = f.font ?? this.defaultFont;
    fmt.font.bold = f.bold ?? false;
    fmt.font.italic = f.italic ?? false;
    fmt.font.strikethrough = f.strike ?? false;
    fmt.font.underline = f.underline ? Excel.RangeUnderlineStyle.single : Excel.RangeUnderlineStyle.none;
    fmt.font.size = f.size ?? 11;
    fmt.font.color = f.color ?? "#000000";
    if (f.fill) fmt.fill.color = f.fill;
    else fmt.fill.clear();
    fmt.horizontalAlignment = (f.hAlign ?? "General") as Excel.HorizontalAlignment;
    fmt.verticalAlignment = (f.vAlign ?? "Bottom") as Excel.VerticalAlignment;
    fmt.wrapText = f.wrap ?? false;
    fmt.indentLevel = f.indent ?? 0;
    const sides = { top: "EdgeTop", bottom: "EdgeBottom", left: "EdgeLeft", right: "EdgeRight" } as const;
    for (const [side, index] of Object.entries(sides) as [keyof typeof sides, Excel.BorderIndex][]) {
      const edge = f.borders?.[side];
      const border = fmt.borders.getItem(index);
      if (!edge) {
        border.style = Excel.BorderLineStyle.none;
        continue;
      }
      border.style = (edge.style ?? "Continuous") as Excel.BorderLineStyle;
      border.color = edge.color;
      border.weight = (edge.weight ?? "Thin") as Excel.BorderWeight;
    }
  }
}

function sameTopLeftAndWidth(a: { col: number; row: number; col2: number }, b: { col: number; row: number; col2: number }) {
  return a.col === b.col && a.row === b.row && a.col2 === b.col2;
}

/**
 * Data validation. One-sided rules use >= or <=. A number rule with no bound at all is a custom
 * rule over the range's top-left cell (`=ISNUMBER(B5)`), so no made-up bound is needed.
 */
export function validationRule(spec: ValidationSpec, topLeft = "A1"): Excel.DataValidationRule | null {
  const r = spec.rule;
  const bounded = (min?: number, max?: number): Excel.BasicDataValidation => {
    if (min !== undefined && max !== undefined) return { formula1: min, formula2: max, operator: Excel.DataValidationOperator.between };
    if (min !== undefined) return { formula1: min, operator: Excel.DataValidationOperator.greaterThanOrEqualTo };
    return { formula1: max!, operator: Excel.DataValidationOperator.lessThanOrEqualTo };
  };
  const open = (r.kind === "decimal" || r.kind === "wholeNumber") && r.min === undefined && r.max === undefined;
  if (open) return { custom: { formula: unboundedNumberFormula(r.kind as "decimal" | "wholeNumber", topLeft) } };
  switch (r.kind) {
    case "list":
      return { list: { inCellDropDown: true, source: r.source } };
    case "decimal":
      return { decimal: bounded(r.min, r.max) };
    case "wholeNumber":
      return { wholeNumber: bounded(r.min, r.max) };
    case "textLength":
      return r.min === undefined && r.max === undefined ? null : { textLength: bounded(r.min, r.max) };
    case "date":
      return { date: { formula1: "1900-01-01", operator: Excel.DataValidationOperator.greaterThan } };
    case "custom":
      return { custom: { formula: r.formula } };
  }
}

/** Custom rule text for "any number" / "any whole number" (relative to the top-left cell). */
export function unboundedNumberFormula(kind: "decimal" | "wholeNumber", topLeft: string): string {
  return kind === "decimal" ? `=ISNUMBER(${topLeft})` : `=AND(ISNUMBER(${topLeft}),${topLeft}=INT(${topLeft}))`;
}

function writeValidation(range: Excel.Range, spec: ValidationSpec | null, topLeft = "A1"): void {
  range.dataValidation.clear();
  if (!spec) return;
  const rule = validationRule(spec, topLeft);
  if (!rule) return;
  range.dataValidation.rule = rule;
  range.dataValidation.ignoreBlanks = true;
  if (spec.prompt) range.dataValidation.prompt = { showPrompt: true, message: spec.prompt.slice(0, 255), title: "" };
  if (spec.error) {
    range.dataValidation.errorAlert = { showAlert: true, style: Excel.DataValidationAlertStyle.stop, title: "Not allowed", message: spec.error.slice(0, 255) };
  }
}
