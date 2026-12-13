/**
 * An in-memory workbook that behaves like Excel for the subset the renderer uses.
 *
 * It applies SheetOps the way the Office.js port does, and it is strict where Excel is strict:
 * a table may not overlap merged cells or another table, merges may not overlap, a named item
 * needs a valid name, and a value written inside a merged area (not its top-left cell) is an
 * error. User actions (`edit`, `click`, `toggle`) run data validation like Excel's Stop alert and
 * fire the same events Excel does. Our own writes fire no events, as with
 * `context.runtime.enableEvents = false` in the real port.
 *
 * It also copies Excel behaviors that bit the real port:
 * - a new workbook has "Sheet1" active; adding or resetting a sheet does not activate it;
 * - text such as "007", "1/2", "12%" or "2024-01-05" written to a General cell is coerced to a
 *   number, date or boolean (format "@" keeps it as text);
 * - names come back unquoted when the sheet name allows it (=OpenUI!$C$5);
 * - removing a table (convertToRange, then clearing its formats) keeps the values but drops
 *   every format in its range;
 * - a mouse click fires a click event every time, for the cell clicked (inside a merged area
 *   that may not be its top-left cell); moving the selection with the keyboard fires only a
 *   selection change;
 * - while a batch is being written, events are off: a value the user types then fires no edit
 *   event. Like the Office port, the fake then reads the watched input cells back after the
 *   batch and reports values that differ from what it wrote;
 * - a cell takes at most 32,767 characters;
 * - cells are written in the Office port's runs (one column, same format), and borders follow
 *   Excel's rules for a range: EdgeTop and EdgeBottom are only its outer lines, so a line inside
 *   the range changes only when InsideHorizontal is set.
 */
import { cellAddress, excelRef, inRange, parseCell, parseRange, type RangeRef } from "../sheet/address";
import { emptySheet, type SheetContent, type WorkbookModel } from "../sheet/model";
import { coerceLikeExcel, excelCoerces, MAX_CELL_TEXT } from "../sheet/coercion";
import { groupRuns, rangeBorders, type BorderIndexName } from "../office/slices";
import type {
  BorderEdge,
  CellEdit,
  CellFormat,
  CellSelection,
  CellSpec,
  CellValue,
  SheetOp,
  ValidationSpec,
  WorkbookPort,
} from "../sheet/types";

const NAME_RE = /^[A-Za-z_\\][A-Za-z0-9_.]*$/;
const CELL_LIKE = /^[A-Za-z]{1,3}\d+$|^[rRcC]\d*$/;

export class FakeWorkbookError extends Error {}

export class FakeWorkbook implements WorkbookPort {
  readonly sheets = new Map<string, SheetContent>([["Sheet1", emptySheet()]]);
  readonly names = new Map<string, string>();
  activeSheet: string | null = "Sheet1";
  selection: CellSelection | null = null;
  /** Every batch applied, in order (tests read the batch count and sizes). */
  readonly batches: SheetOp[][] = [];
  private editListeners = new Set<(edits: CellEdit[]) => void>();
  private selectListeners = new Set<(selection: CellSelection) => void>();
  private clickListeners = new Set<(selection: CellSelection) => void>();
  private changeListeners = new Set<() => void>();
  /** True while a batch is being written (events off, as with enableEvents = false). */
  private writing = false;
  /** What our own writes put in each cell, by "sheet!address". */
  private written = new Map<string, CellValue | undefined>();
  private watched = new Map<string, string[]>();

  watch(sheet: string, addresses: string[]): void {
    this.watched.set(sheet, addresses);
  }

  /** Edits made while events were off: report watched cells that differ from what we wrote. */
  private reconcile(): void {
    const edits: CellEdit[] = [];
    for (const [sheet, addresses] of this.watched) {
      const content = this.sheets.get(sheet);
      if (!content) continue;
      for (const address of addresses) {
        const key = `${sheet}!${address}`;
        if (!this.written.has(key)) continue;
        const now = content.cells.get(address)?.value;
        const wrote = this.written.get(key);
        if ((now ?? "") !== (wrote ?? "")) {
          edits.push({ sheet, address, value: now ?? null });
          this.written.set(key, now);
        }
      }
    }
    if (edits.length) for (const l of this.editListeners) l(edits);
  }

  /** Optional delay per batch, to mimic Excel's round trip in previews. */
  latencyMs = 0;
  private queue: Promise<void> = Promise.resolve();

  apply(ops: SheetOp[]): Promise<void> {
    const run = async () => {
      this.writing = true;
      try {
        if (this.latencyMs) await new Promise((r) => setTimeout(r, this.latencyMs));
        for (const op of ops) this.applyOne(op);
        this.batches.push(ops);
      } finally {
        this.writing = false;
      }
      for (const l of this.changeListeners) l();
      this.reconcile();
    };
    this.queue = this.queue.then(run, run);
    return this.queue;
  }

  onEdit(listener: (edits: CellEdit[]) => void) {
    this.editListeners.add(listener);
    return () => void this.editListeners.delete(listener);
  }

  onSelect(listener: (selection: CellSelection) => void) {
    this.selectListeners.add(listener);
    return () => void this.selectListeners.delete(listener);
  }

  /** Single mouse clicks on a cell (worksheet.onSingleClicked in Excel). */
  onClick(listener: (selection: CellSelection) => void) {
    this.clickListeners.add(listener);
    return () => void this.clickListeners.delete(listener);
  }

  /** Any change to the workbook (for previews). */
  onChange(listener: () => void) {
    this.changeListeners.add(listener);
    return () => void this.changeListeners.delete(listener);
  }

  async select(sheet: string, address: string): Promise<void> {
    this.selection = { sheet, address };
  }

  // ─── What a user does ───

  /**
   * Type a value into a cell (or pick it from its dropdown). Returns false when the cell's data
   * validation rejects it, as Excel's Stop alert does; nothing changes then.
   */
  edit(address: string, value: CellValue, sheetName = this.activeSheet ?? ""): boolean {
    const sheet = this.sheet(sheetName);
    const anchor = this.anchorOf(sheet, address);
    const validation = this.validationAt(sheet, anchor);
    if (validation && !passes(validation, value)) return false;
    const prev = sheet.cells.get(anchor) ?? {};
    // Typing over a formula replaces it, as in Excel.
    sheet.cells.set(anchor, { ...prev, value, formula: undefined });
    for (const l of this.changeListeners) l();
    if (this.writing) return true; // events are off while a batch is written
    this.written.set(`${sheetName}!${anchor}`, value);
    for (const l of this.editListeners) l([{ sheet: sheetName, address: anchor, value }]);
    return true;
  }

  /** Click a checkbox cell. */
  toggle(address: string, sheetName = this.activeSheet ?? ""): void {
    const sheet = this.sheet(sheetName);
    if (!this.hasCheckbox(sheet, address)) throw new FakeWorkbookError(`${address} has no checkbox`);
    this.edit(address, !(sheet.cells.get(address)?.value === true), sheetName);
  }

  /** Click a cell with the mouse: a click event every time, a selection event when it moves. */
  click(address: string, sheetName = this.activeSheet ?? ""): void {
    const anchor = this.anchorOf(this.sheet(sheetName), address);
    this.move(anchor, sheetName);
    for (const l of this.clickListeners) l({ sheet: sheetName, address });
  }

  /** Move the selection with the keyboard (arrows, Tab, Enter): no click event. */
  move(address: string, sheetName = this.activeSheet ?? ""): void {
    const anchor = this.anchorOf(this.sheet(sheetName), address);
    if (this.selection?.sheet === sheetName && this.selection.address === anchor) return;
    this.selection = { sheet: sheetName, address: anchor };
    for (const l of this.selectListeners) l({ sheet: sheetName, address: anchor });
  }

  // ─── Reading ───

  sheet(name: string): SheetContent {
    const s = this.sheets.get(name);
    if (!s) throw new FakeWorkbookError(`no sheet ${name}`);
    return s;
  }

  value(address: string, sheetName = this.activeSheet ?? ""): CellValue | undefined {
    return this.sheet(sheetName).cells.get(address)?.value;
  }

  /** The displayed text of every non-empty cell, by address. */
  values(sheetName = this.activeSheet ?? ""): Record<string, CellValue> {
    const out: Record<string, CellValue> = {};
    for (const [a, c] of this.sheet(sheetName).cells) if (c.value != null && c.value !== "") out[a] = c.value;
    return out;
  }

  /** Find the first cell whose value matches. */
  find(match: CellValue | RegExp, sheetName = this.activeSheet ?? ""): string | null {
    for (const [a, c] of this.sheet(sheetName).cells) {
      if (match instanceof RegExp ? match.test(String(c.value ?? "")) : c.value === match) return a;
    }
    return null;
  }

  /** Resolve a workbook name to its sheet and address. */
  resolveName(name: string): { sheet: string; address: string } | null {
    const ref = this.names.get(name);
    if (!ref) return null;
    const m = /^=?(?:'((?:[^']|'')+)'|([^'!]+))!(.+)$/.exec(ref);
    if (!m) return null;
    return { sheet: (m[1] ?? m[2]).replace(/''/g, "'"), address: m[3].replace(/\$/g, "") };
  }

  hasCheckbox(sheet: SheetContent, address: string): boolean {
    const cell = parseCell(address);
    return [...sheet.checkboxes].some((r) => inRange(cell, parseRange(r)));
  }

  validationAt(sheet: SheetContent, address: string): ValidationSpec | undefined {
    const cell = parseCell(address);
    for (const [r, v] of sheet.validations) if (inRange(cell, parseRange(r))) return v;
    return undefined;
  }

  /** The workbook as a plain model (tests compare it with what the renderer wanted). */
  toModel(): WorkbookModel {
    return { sheets: this.sheets, names: this.names };
  }

  // ─── Applying ops ───

  private anchorOf(sheet: SheetContent, address: string): string {
    const cell = parseCell(address);
    for (const m of sheet.merges) {
      const r = parseRange(m);
      if (inRange(cell, r)) return cellAddress(r.col, r.row);
    }
    return address;
  }

  private applyOne(op: SheetOp): void {
    if (op.op === "name") {
      if (op.ref === null) {
        if (!this.names.delete(op.name)) throw new FakeWorkbookError(`no name ${op.name}`);
        return;
      }
      if (!NAME_RE.test(op.name) || CELL_LIKE.test(op.name) || op.name.length > 255) {
        throw new FakeWorkbookError(`invalid name ${op.name}`);
      }
      // Excel stores the reference as a formula and drops quotes it does not need.
      this.names.set(op.name, excelRef(op.ref));
      return;
    }
    if (op.op === "sheet") {
      if (op.reset || !this.sheets.has(op.sheet)) {
        for (const name of [...this.names.keys()]) if (this.resolveName(name)?.sheet === op.sheet) this.names.delete(name);
        this.sheets.set(op.sheet, emptySheet());
      }
      const s = this.sheet(op.sheet);
      s.gridlines = op.gridlines;
      s.tabColor = op.tabColor;
      if (op.activate) this.activeSheet = op.sheet;
      return;
    }
    const s = this.sheet(op.sheet);
    switch (op.op) {
      case "cells":
        // Written in the same runs as the Office port, with Excel's border rules for a range.
        for (const run of groupRuns(op.cells)) {
          const start = parseCell(run.address);
          const addresses = run.specs.map((_, i) => cellAddress(start.col, start.row + i));
          const borders = run.specs[0] ? excelRangeBorders(addresses.map((a) => s.cells.get(a)?.format?.borders), rangeBorders(run.specs[0].format ?? {}, run.rows)) : [];
          run.specs.forEach((spec, i) => {
            const address = addresses[i];
            this.writeCell(s, address, spec && withBorders(spec, borders[i]));
            this.written.set(`${op.sheet}!${address}`, s.cells.get(address)?.value);
          });
        }
        return;
      case "merge": {
        const r = parseRange(op.range);
        for (const m of s.merges) {
          if (overlaps(r, parseRange(m))) throw new FakeWorkbookError(`merge ${op.range} overlaps ${m}`);
        }
        for (const [name, t] of s.tables) {
          if (overlaps(r, parseRange(t.range))) throw new FakeWorkbookError(`merge ${op.range} inside table ${name}`);
        }
        // Excel keeps only the top-left value.
        for (let row = r.row; row <= r.row2; row++) {
          for (let col = r.col; col <= r.col2; col++) {
            if (row === r.row && col === r.col) continue;
            const c = s.cells.get(cellAddress(col, row));
            if (c?.value != null && c.value !== "") throw new FakeWorkbookError(`merge ${op.range} drops a value at ${cellAddress(col, row)}`);
          }
        }
        s.merges.add(op.range);
        return;
      }
      case "unmerge":
        if (!s.merges.delete(op.range)) throw new FakeWorkbookError(`no merge ${op.range}`);
        return;
      case "columnWidth":
        if (op.width === null) s.colWidths.delete(op.col);
        else s.colWidths.set(op.col, op.width);
        return;
      case "rowHeight":
        if (op.height === null) s.rowHeights.delete(op.row);
        else s.rowHeights.set(op.row, op.height);
        return;
      case "validation":
        if (op.spec === null) s.validations.delete(op.range);
        else s.validations.set(op.range, op.spec);
        return;
      case "checkbox":
        if (op.on) s.checkboxes.add(op.range);
        else s.checkboxes.delete(op.range);
        return;
      case "table": {
        if (op.spec === null) {
          const old = s.tables.get(op.name);
          if (!old || !s.tables.delete(op.name)) throw new FakeWorkbookError(`no table ${op.name}`);
          // convertToRange + clear formats: values stay, formats go.
          for (const a of cellsOfRange(old.range)) {
            const c = s.cells.get(a);
            if (c?.format) s.cells.set(a, { ...c, format: undefined });
          }
          return;
        }
        const existing = s.tables.get(op.name);
        if (existing && existing.range !== op.spec.range) {
          const [a, b] = [parseRange(existing.range), parseRange(op.spec.range)];
          if (a.col !== b.col || a.row !== b.row || a.col2 !== b.col2) {
            throw new FakeWorkbookError(`table ${op.name} can only grow or shrink in rows (${existing.range} -> ${op.spec.range})`);
          }
        }
        if (!/^[A-Za-z_][A-Za-z0-9_]*$/.test(op.name)) throw new FakeWorkbookError(`invalid table name ${op.name}`);
        const r = parseRange(op.spec.range);
        for (const m of s.merges) {
          if (overlaps(r, parseRange(m))) throw new FakeWorkbookError(`table ${op.name} overlaps merge ${m}`);
        }
        for (const [name, t] of s.tables) {
          if (name !== op.name && overlaps(r, parseRange(t.range))) {
            throw new FakeWorkbookError(`table ${op.name} overlaps table ${name}`);
          }
        }
        // Excel needs unique, non-empty header texts.
        const headers: string[] = [];
        for (let col = r.col; col <= r.col2; col++) {
          headers.push(String(s.cells.get(cellAddress(col, r.row))?.value ?? ""));
        }
        if (headers.some((h) => h === "") || new Set(headers.map((h) => h.toLowerCase())).size !== headers.length) {
          throw new FakeWorkbookError(`table ${op.name} needs unique headers, got ${JSON.stringify(headers)}`);
        }
        s.tables.set(op.name, op.spec);
        return;
      }
      case "chart":
        if (op.spec === null) {
          if (!s.charts.delete(op.name)) throw new FakeWorkbookError(`no chart ${op.name}`);
        } else s.charts.set(op.name, op.spec);
        return;
    }
  }

  private writeCell(s: SheetContent, address: string, spec: CellSpec | null) {
    const cell = parseCell(address);
    if (spec?.value != null && spec.value !== "") {
      for (const m of s.merges) {
        const r = parseRange(m);
        if (inRange(cell, r) && (cell.col !== r.col || cell.row !== r.row)) {
          throw new FakeWorkbookError(`value written at ${address} inside merge ${m}`);
        }
      }
    }
    if (typeof spec?.value === "string" && spec.value.length > MAX_CELL_TEXT) {
      throw new FakeWorkbookError(`text at ${address} is over Excel's ${MAX_CELL_TEXT}-character cell limit`);
    }
    if (spec === null) s.cells.delete(address);
    else if (typeof spec.value === "string" && !spec.formula && spec.format?.numberFormat !== "@" && excelCoerces(spec.value)) {
      s.cells.set(address, { ...spec, value: coerceLikeExcel(spec.value) });
    } else s.cells.set(address, spec);
  }
}

type Borders = NonNullable<CellFormat["borders"]>;

/**
 * The borders each cell of a one-column range ends up with when Excel sets `settings` on the
 * range: EdgeTop on the first cell, EdgeBottom on the last, EdgeLeft and EdgeRight on all, and
 * InsideHorizontal on the lines between cells. A line the settings do not name keeps its old
 * value, so an old bottom border inside the range stays unless InsideHorizontal is set.
 */
export function excelRangeBorders(old: (Borders | undefined)[], settings: [BorderIndexName, BorderEdge | null][]): Borders[] {
  const out = old.map((b) => ({ ...b }));
  const set = (cell: Borders, side: keyof Borders, edge: BorderEdge | null) => {
    if (edge) cell[side] = edge;
    else delete cell[side];
  };
  const last = out.length - 1;
  for (const [index, edge] of settings) {
    out.forEach((cell, i) => {
      if (index === "EdgeLeft") set(cell, "left", edge);
      if (index === "EdgeRight") set(cell, "right", edge);
      if (index === "EdgeTop" && i === 0) set(cell, "top", edge);
      if (index === "EdgeBottom" && i === last) set(cell, "bottom", edge);
      if (index === "InsideHorizontal") {
        if (i > 0) set(cell, "top", edge);
        if (i < last) set(cell, "bottom", edge);
      }
    });
  }
  return out;
}

/** The spec as written, with the borders Excel really drew (the spec itself when they match). */
function withBorders(spec: CellSpec, borders: Borders | undefined): CellSpec {
  if (!borders) return spec;
  const wanted = spec.format?.borders ?? {};
  const sides = ["top", "bottom", "left", "right"] as const;
  if (sides.every((side) => JSON.stringify(wanted[side]) === JSON.stringify(borders[side]))) return spec;
  return { ...spec, format: { ...spec.format, borders } };
}

function cellsOfRange(range: string): string[] {
  const r = parseRange(range);
  const out: string[] = [];
  for (let row = r.row; row <= r.row2; row++) for (let col = r.col; col <= r.col2; col++) out.push(cellAddress(col, row));
  return out;
}

function overlaps(a: RangeRef, b: RangeRef): boolean {
  return a.col <= b.col2 && b.col <= a.col2 && a.row <= b.row2 && b.row <= a.row2;
}

/** Excel's data validation check for a typed value (blank always passes, as with ignoreBlanks). */
export function passes(spec: ValidationSpec, value: CellValue): boolean {
  if (value === null || value === "") return true;
  const rule = spec.rule;
  switch (rule.kind) {
    case "list":
      return rule.items.some((item) => item.toLowerCase() === String(value).toLowerCase());
    case "decimal":
    case "wholeNumber": {
      const n = typeof value === "number" ? value : Number(value);
      if (typeof value === "boolean" || !Number.isFinite(n)) return false;
      if (rule.kind === "wholeNumber" && !Number.isInteger(n)) return false;
      return (rule.min === undefined || n >= rule.min) && (rule.max === undefined || n <= rule.max);
    }
    case "textLength": {
      const len = String(value).length;
      return (rule.min === undefined || len >= rule.min) && (rule.max === undefined || len <= rule.max);
    }
    case "date":
      return typeof value === "number" || !Number.isNaN(Date.parse(String(value)));
    case "custom":
      // The fake does not evaluate Excel formulas; custom rules are checked by the renderer too.
      return true;
  }
}
