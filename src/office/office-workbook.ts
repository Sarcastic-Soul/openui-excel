/**
 * The WorkbookPort over Office.js (Excel JavaScript API).
 *
 * One `apply(ops)` is one `Excel.run` with one main `context.sync()` (plus one sync up front to
 * read which sheets, tables, charts and names exist, and one for chart series options). Our own
 * writes run with `context.runtime.enableEvents = false`, so only the user's edits come back.
 *
 * Requirement sets: ExcelApi 1.8 for everything except collection-level events (1.9, checked),
 * Table.resize (1.13, falls back to delete + add) and cell checkboxes (1.18, falls back to a
 * TRUE/FALSE dropdown). Excel on the web supports all of them.
 */
import { parseRange } from "../sheet/address";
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
const UNBOUNDED = 9.99e307;

const supports = (version: string) => Office.context.requirements.isSetSupported("ExcelApi", version);

/** 'Sheet name'!$A$1:$B$2 -> { sheet, address } */
function splitRef(ref: string): { sheet: string; address: string } {
  const m = /^=?'((?:[^']|'')+)'!(.+)$/.exec(ref);
  if (!m) throw new Error(`not a sheet reference: ${ref}`);
  return { sheet: m[1].replace(/''/g, "'"), address: m[2].replace(/\$/g, "") };
}

export class OfficeWorkbook implements WorkbookPort {
  private queue: Promise<void> = Promise.resolve();
  private editListeners = new Set<(edits: CellEdit[]) => void>();
  private selectListeners = new Set<(selection: CellSelection) => void>();
  private sheetNames = new Map<string, string>();
  private readonly checkboxes = supports("1.18");
  private readonly tableResize = supports("1.13");
  /** Errors from the last batch, for the task pane. */
  lastErrors: string[] = [];

  /** Listen for the user's edits and selections on every sheet. */
  async start(): Promise<void> {
    await Excel.run(async (context) => {
      const sheets = context.workbook.worksheets;
      if (supports("1.9")) {
        sheets.onChanged.add((e) => this.changed(e));
        sheets.onSelectionChanged.add((e) => this.selected(e));
      }
      await context.sync();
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

  apply(ops: SheetOp[]): Promise<void> {
    const run = async () => {
      this.lastErrors = [];
      try {
        await this.run(ops);
      } catch (error) {
        // One bad op fails the whole sync. Apply the batch again op by op and skip what fails.
        for (const op of ops) {
          try {
            await this.run([op]);
          } catch (e) {
            this.lastErrors.push(`${op.op}: ${e instanceof Error ? e.message : String(e)}`);
          }
        }
        console.warn("OpenUI: batch failed, applied op by op", error, this.lastErrors);
      }
    };
    this.queue = this.queue.then(run, run);
    return this.queue;
  }

  // ─── Events ───

  private async sheetName(context: Excel.RequestContext, id: string): Promise<string> {
    let name = this.sheetNames.get(id);
    if (!name) {
      const sheet = context.workbook.worksheets.getItem(id).load("name");
      await context.sync();
      name = sheet.name;
      this.sheetNames.set(id, name);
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
          const r = { col: range.columnIndex + j, row: range.rowIndex + i };
          edits.push({ sheet, address: `${colLetters(r.col)}${r.row + 1}`, value: value as CellValue });
        }),
      );
      for (const l of this.editListeners) l(edits);
    }).catch((err) => console.warn("OpenUI: could not read an edit", err));
  }

  private async selected(e: Excel.WorksheetSelectionChangedEventArgs): Promise<void> {
    await Excel.run(async (context) => {
      const sheet = await this.sheetName(context, e.worksheetId);
      const address = e.address.split(":")[0];
      for (const l of this.selectListeners) l({ sheet, address });
    }).catch(() => {});
  }

  // ─── Applying ops ───

  private async run(ops: SheetOp[]): Promise<void> {
    await Excel.run(async (context) => {
      context.runtime.enableEvents = false;
      const book = context.workbook;
      const touched = new Set(ops.filter((o) => o.op !== "name").map((o) => (o as { sheet: string }).sheet));
      for (const o of ops) if (o.op === "chart" && o.spec) touched.add(o.spec.dataSheet);

      // Read what exists: sheets, their tables and charts, the workbook names.
      const found = new Map<string, Excel.Worksheet>();
      for (const name of touched) found.set(name, book.worksheets.getItemOrNullObject(name));
      const names = book.names.load("items/name,items/formula");
      const tablesOf = new Map<string, Excel.TableCollection>();
      const chartsOf = new Map<string, Excel.ChartCollection>();
      await context.sync();
      const sheets = new Map<string, Excel.Worksheet>();
      for (const [name, s] of found) {
        const sheet = s.isNullObject ? book.worksheets.add(name) : s;
        sheets.set(name, sheet);
        tablesOf.set(name, sheet.tables.load("items/name"));
        chartsOf.set(name, sheet.charts.load("items/name"));
      }
      const tableRanges = new Map<string, Excel.Range>();
      await context.sync();
      for (const tables of tablesOf.values()) for (const t of tables.items) tableRanges.set(t.name, t.getRange().load("address"));
      await context.sync();

      const existingNames = new Map(names.items.map((n) => [n.name, n.formula]));
      const sheet = (name: string) => sheets.get(name)!;
      const rangeOf = (ref: string) => {
        const { sheet: s, address } = splitRef(ref);
        return (sheets.get(s) ?? book.worksheets.getItem(s)).getRange(address);
      };
      const smooth: { sheet: string; name: string }[] = [];

      for (const op of ops) {
        switch (op.op) {
          case "sheet": {
            const s = sheet(op.sheet);
            if (op.reset) this.reset(s, tablesOf.get(op.sheet)!, chartsOf.get(op.sheet)!, names.items, op.sheet);
            s.showGridlines = op.gridlines;
            if (op.tabColor) s.tabColor = op.tabColor;
            if (op.reset || op.activate) s.activate();
            break;
          }
          case "cells":
            for (const [address, spec] of op.cells) writeCell(sheet(op.sheet).getRange(address), spec);
            break;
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
          case "validation":
            writeValidation(sheet(op.sheet).getRange(op.range), op.spec);
            break;
          case "checkbox": {
            const range = sheet(op.sheet).getRange(op.range);
            if (this.checkboxes) range.control = { type: op.on ? Excel.CellControlType.checkbox : Excel.CellControlType.empty };
            else writeValidation(range, op.on ? { rule: { kind: "list", source: "TRUE,FALSE", items: ["TRUE", "FALSE"] } } : null);
            break;
          }
          case "table": {
            const tables = tablesOf.get(op.sheet)!;
            const existing = tables.items.find((t) => t.name === op.name);
            if (!op.spec) {
              existing?.delete();
              break;
            }
            const current = tableRanges.get(op.name)?.address.replace(/^.*!/, "");
            const wanted = parseRange(op.spec.range);
            if (existing && current === op.spec.range) {
              existing.style = op.spec.style;
            } else if (existing && this.tableResize && current && sameTopLeftAndWidth(parseRange(current), wanted)) {
              existing.resize(op.spec.range);
              existing.style = op.spec.style;
            } else {
              existing?.delete();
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
            chart.setPosition(`${colLetters(anchor.col)}${anchor.row + 1}`, `${colLetters(anchor.col2)}${anchor.row2 + 1}`);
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
            if (had !== undefined) {
              if (op.ref && had === `=${op.ref}`) break;
              book.names.getItem(op.name).delete();
              existingNames.delete(op.name);
            }
            if (op.ref) {
              book.names.add(op.name, `=${op.ref}`);
              existingNames.set(op.name, `=${op.ref}`);
            }
            break;
          }
        }
      }
      await context.sync();

      if (smooth.length) {
        const series = smooth.map((s) => sheet(s.sheet).charts.getItem(s.name).series.load("items"));
        await context.sync();
        for (const list of series) for (const s of list.items) s.smooth = true;
      }
      context.runtime.enableEvents = true;
      await context.sync();
    });
  }

  /** Wipe a sheet we own: tables, charts, names on it, merges, contents and formats. */
  private reset(sheet: Excel.Worksheet, tables: Excel.TableCollection, charts: Excel.ChartCollection, names: Excel.NamedItem[], sheetName: string) {
    for (const t of tables.items) t.delete();
    for (const c of charts.items) c.delete();
    for (const n of names) if (n.formula?.startsWith(`='${sheetName.replace(/'/g, "''")}'!`)) n.delete();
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
}

function sameTopLeftAndWidth(a: { col: number; row: number; col2: number }, b: { col: number; row: number; col2: number }) {
  return a.col === b.col && a.row === b.row && a.col2 === b.col2;
}

function colLetters(col: number): string {
  let s = "";
  for (let n = col + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
}

/** Write a cell's content and set every format property (unset ones back to Excel's defaults). */
function writeCell(range: Excel.Range, spec: CellSpec | null): void {
  if (spec === null) {
    range.clear(Excel.ClearApplyTo.contents);
    range.clear(Excel.ClearApplyTo.formats);
    return;
  }
  if (spec.formula) range.formulas = [[spec.formula]];
  else {
    const v = spec.value ?? "";
    // Text that starts like a formula is stored as text.
    range.values = [[typeof v === "string" && /^[=+@]/.test(v) ? `'${v}` : v]];
  }
  applyFormat(range, spec.format ?? {});
  if (spec.link) range.hyperlink = { address: spec.link, textToDisplay: String(spec.value ?? spec.link) };
}

function applyFormat(range: Excel.Range, f: CellFormat): void {
  const fmt = range.format;
  fmt.font.bold = f.bold ?? false;
  fmt.font.italic = f.italic ?? false;
  fmt.font.strikethrough = f.strike ?? false;
  fmt.font.underline = f.underline ? Excel.RangeUnderlineStyle.single : Excel.RangeUnderlineStyle.none;
  fmt.font.size = f.size ?? 11;
  fmt.font.color = f.color ?? "#000000";
  if (f.font) fmt.font.name = f.font;
  if (f.fill) fmt.fill.color = f.fill;
  else fmt.fill.clear();
  fmt.horizontalAlignment = (f.hAlign ?? "General") as Excel.HorizontalAlignment;
  fmt.verticalAlignment = (f.vAlign ?? "Bottom") as Excel.VerticalAlignment;
  fmt.wrapText = f.wrap ?? false;
  fmt.indentLevel = f.indent ?? 0;
  range.numberFormat = [[f.numberFormat ?? "General"]];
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

function writeValidation(range: Excel.Range, spec: ValidationSpec | null): void {
  range.dataValidation.clear();
  if (!spec) return;
  const r = spec.rule;
  const between = (min?: number, max?: number) => ({
    formula1: min ?? -UNBOUNDED,
    formula2: max ?? UNBOUNDED,
    operator: Excel.DataValidationOperator.between,
  });
  switch (r.kind) {
    case "list":
      range.dataValidation.rule = { list: { inCellDropDown: true, source: r.source } };
      break;
    case "decimal":
      range.dataValidation.rule = { decimal: between(r.min, r.max) };
      break;
    case "wholeNumber":
      range.dataValidation.rule = { wholeNumber: between(r.min, r.max) };
      break;
    case "textLength":
      range.dataValidation.rule = { textLength: between(r.min ?? 0, r.max) };
      break;
    case "date":
      range.dataValidation.rule = { date: { formula1: "1900-01-01", operator: Excel.DataValidationOperator.greaterThan } };
      break;
    case "custom":
      range.dataValidation.rule = { custom: { formula: r.formula } };
      break;
  }
  range.dataValidation.ignoreBlanks = true;
  if (spec.prompt) range.dataValidation.prompt = { showPrompt: true, message: spec.prompt.slice(0, 255), title: "" };
  if (spec.error) {
    range.dataValidation.errorAlert = { showAlert: true, style: Excel.DataValidationAlertStyle.stop, title: "Not allowed", message: spec.error.slice(0, 255) };
  }
}
