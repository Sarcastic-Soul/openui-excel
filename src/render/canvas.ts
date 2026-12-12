/**
 * The drawing surface painters write to during one render: cells, merges, tables, charts,
 * validation, checkboxes and names on the UI sheet, chart data and dropdown lists on the data
 * sheet, plus the controls and clickable cells the renderer maps edits and clicks back to.
 *
 * Positions are 0-based columns and rows on the UI sheet. Sizes are pixels.
 */
import { cellAddress, rangeAddress, sheetRef, type RangeRef } from "../sheet/address";
import { emptySheet, type SheetContent, type WorkbookModel } from "../sheet/model";
import type {
  BorderEdge,
  CellFormat,
  CellSpec,
  CellValue,
  ChartSpec,
  ValidationSpec,
} from "../sheet/types";
import { theme } from "./theme";

/** Where a painter draws: a top-left cell and a width in columns. It returns rows used. */
export interface Box {
  col: number;
  row: number;
  width: number;
}

/** A cell the user types into; `accept` turns the typed value into OpenUI state. */
export interface Control {
  sheet: string;
  address: string;
  key: string;
  accept(value: CellValue): void;
}

/** A cell that acts as a button: selecting it runs `run`. */
export interface Clickable {
  sheet: string;
  address: string;
  label: string;
  run(): void;
}

/** Column bands on the data sheet, kept across renders so chart ranges stay put. */
export interface DataBands {
  bands: Map<string, { col: number; width: number }>;
  next: number;
}

export const newDataBands = (): DataBands => ({ bands: new Map(), next: 0 });

const lineHeight = (size: number) => Math.round(size * 1.34 + 3);
const charWidth = (size: number, bold?: boolean) => size * (bold ? 0.62 : 0.56);

/** Text length in pixels, roughly, for row-height estimates (Excel does not autofit merges). */
export function textHeight(text: string, size: number, widthPx: number, bold?: boolean): number {
  const usable = Math.max(20, widthPx - 10);
  let lines = 0;
  for (const line of text.split("\n")) {
    lines += Math.max(1, Math.ceil((line.length * charWidth(size, bold)) / usable));
  }
  return lines * lineHeight(size) + 6;
}

export class Canvas {
  readonly model: WorkbookModel = { sheets: new Map(), names: new Map() };
  readonly ui: SheetContent;
  readonly data: SheetContent;
  readonly controls = new Map<string, Control>();
  readonly clickables = new Map<string, Clickable>();
  /** Rightmost UI column written, to place the state panel after it. */
  maxCol = 0;
  private usedNames = new Set<string>();

  constructor(
    readonly sheetName: string,
    readonly dataSheetName: string,
    private dataBands: DataBands,
  ) {
    this.ui = emptySheet();
    this.ui.tabColor = theme.accent;
    this.data = emptySheet();
    this.data.gridlines = true;
    this.model.sheets.set(sheetName, this.ui);
    this.model.sheets.set(dataSheetName, this.data);
  }

  // ─── Cells ───

  colWidthPx(col: number): number {
    return this.ui.colWidths.get(col) ?? theme.defaultColWidth;
  }

  /** Grow a UI column to fit about `chars` characters (never shrinks; at most 280 px). Returns the width. */
  fitColumn(col: number, chars: number): number {
    const current = this.colWidthPx(col);
    const wanted = Math.min(280, Math.ceil(chars * 7 + 12));
    if (wanted > current) this.ui.colWidths.set(col, wanted);
    return Math.max(current, wanted);
  }

  boxWidthPx(box: Box): number {
    let w = 0;
    for (let c = box.col; c < box.col + box.width; c++) w += this.colWidthPx(c);
    return w;
  }

  /** Write one cell, merging its format over what an outer painter already set there. */
  cell(col: number, row: number, spec: CellSpec): string {
    const address = cellAddress(col, row);
    const prev = this.ui.cells.get(address);
    this.ui.cells.set(address, mergeSpec(prev, spec));
    this.maxCol = Math.max(this.maxCol, col);
    return address;
  }

  /** Add format to every cell of a range without replacing what is there (fills, borders). */
  decorate(range: RangeRef, format: CellFormat): void {
    for (let row = range.row; row <= range.row2; row++) {
      for (let col = range.col; col <= range.col2; col++) {
        const address = cellAddress(col, row);
        const prev = this.ui.cells.get(address);
        this.ui.cells.set(address, { ...prev, format: { ...format, ...prev?.format, borders: { ...format.borders, ...prev?.format?.borders } } });
      }
    }
    this.maxCol = Math.max(this.maxCol, range.col2);
  }

  /** A thin outline around a range (cards, forms). */
  outline(range: RangeRef, edge: BorderEdge = { color: theme.border }): void {
    for (let col = range.col; col <= range.col2; col++) {
      this.addBorder(col, range.row, "top", edge);
      this.addBorder(col, range.row2, "bottom", edge);
    }
    for (let row = range.row; row <= range.row2; row++) {
      this.addBorder(range.col, row, "left", edge);
      this.addBorder(range.col2, row, "right", edge);
    }
  }

  addBorder(col: number, row: number, side: "top" | "bottom" | "left" | "right", edge: BorderEdge) {
    const address = cellAddress(col, row);
    const prev = this.ui.cells.get(address);
    const borders = { ...prev?.format?.borders };
    if (!borders[side]) borders[side] = edge;
    this.ui.cells.set(address, { ...prev, format: { ...prev?.format, borders } });
  }

  /**
   * A value across `width` columns: merged when wider than one column, with the fill copied to
   * the covered cells. Long text wraps and the row grows to fit. Returns the cell address.
   */
  span(box: Box, value: CellValue, format: CellFormat = {}, extra: Omit<CellSpec, "value" | "format"> = {}): string {
    const width = Math.max(1, box.width);
    const text = value == null ? "" : String(value);
    const size = format.size ?? theme.fontSize;
    const fits = textHeight(text, size, this.boxWidthPx({ ...box, width }), format.bold) <= lineHeight(size) + 6;
    const wrap = format.wrap ?? !fits;
    const address = this.cell(box.col, box.row, { value, format: { vAlign: "Center", ...format, wrap }, ...extra });
    if (width > 1) this.merge({ col: box.col, row: box.row, col2: box.col + width - 1, row2: box.row }, format);
    const needed = wrap ? textHeight(text, size, this.boxWidthPx({ ...box, width }), format.bold) : lineHeight(size) + 6;
    this.rowHeight(box.row, needed);
    return address;
  }

  merge(range: RangeRef, format: CellFormat = {}): void {
    if (range.col === range.col2 && range.row === range.row2) return;
    this.ui.merges.add(rangeAddress(range));
    // Excel draws a merged cell's fill and borders from the cells it covers, so copy the fill to
    // all of them and each border side to the cells on that edge (and off the inner cells).
    const anchor = this.ui.cells.get(cellAddress(range.col, range.row))?.format;
    const fill = format.fill ?? anchor?.fill;
    const edges = { ...anchor?.borders, ...format.borders };
    for (let row = range.row; row <= range.row2; row++) {
      for (let col = range.col; col <= range.col2; col++) {
        const address = cellAddress(col, row);
        const prev = this.ui.cells.get(address);
        const borders = { ...prev?.format?.borders };
        const onEdge = { top: row === range.row, bottom: row === range.row2, left: col === range.col, right: col === range.col2 };
        for (const side of ["top", "bottom", "left", "right"] as const) {
          if (!edges[side]) continue;
          if (onEdge[side]) borders[side] ??= edges[side];
          else if (borders[side] === edges[side]) delete borders[side];
        }
        const next = { ...prev?.format, borders };
        if (fill) next.fill ??= fill;
        this.ui.cells.set(address, { ...prev, format: next });
      }
    }
    this.maxCol = Math.max(this.maxCol, range.col2);
  }

  /** Grow a row to at least `px` pixels. */
  rowHeight(row: number, px: number): void {
    const h = Math.max(this.ui.rowHeights.get(row) ?? theme.defaultRowHeight, Math.round(px));
    if (h !== theme.defaultRowHeight) this.ui.rowHeights.set(row, h);
  }

  // ─── Excel objects ───

  /** A unique, valid Excel name built from a readable base. */
  uniqueName(base: string, prefix: string): string {
    let name = `${prefix}${base.replace(/[^A-Za-z0-9_]/g, "_")}`.slice(0, 200);
    if (/^[A-Za-z]{1,3}\d+$/.test(name)) name = `_${name}`;
    let candidate = name;
    for (let i = 2; this.usedNames.has(candidate.toLowerCase()); i++) candidate = `${name}_${i}`;
    this.usedNames.add(candidate.toLowerCase());
    return candidate;
  }

  table(name: string, range: RangeRef, style = theme.tableStyle): void {
    this.ui.tables.set(name, { range: rangeAddress(range), style });
    this.maxCol = Math.max(this.maxCol, range.col2);
  }

  chart(name: string, spec: ChartSpec): void {
    this.ui.charts.set(name, spec);
  }

  validation(range: RangeRef, spec: ValidationSpec): void {
    this.ui.validations.set(rangeAddress(range), spec);
  }

  checkbox(col: number, row: number, checked: boolean, format: CellFormat = {}): string {
    const address = this.cell(col, row, { value: checked, format: { hAlign: "Center", vAlign: "Center", ...format } });
    this.ui.checkboxes.add(address);
    return address;
  }

  /** A workbook name for a UI cell. The first claim wins. */
  name(name: string, address: string, sheet = this.sheetName): void {
    if (!this.model.names.has(name)) this.model.names.set(name, sheetRef(sheet, address));
  }

  control(control: Omit<Control, "sheet">): void {
    this.controls.set(control.address, { sheet: this.sheetName, ...control });
  }

  clickable(address: string, label: string, run: () => void): void {
    this.clickables.set(address, { sheet: this.sheetName, address, label, run });
  }

  // ─── Data sheet ───

  /**
   * Write a block of values to the data sheet in this key's column band (kept across renders, so
   * a chart's ranges only change when its data changes shape). Returns the block's range.
   */
  dataBlock(key: string, title: string, rows: CellValue[][]): RangeRef {
    const width = Math.max(1, ...rows.map((r) => r.length));
    let band = this.dataBands.bands.get(key);
    if (!band || band.width < width) {
      band = { col: this.dataBands.next, width: Math.max(width, band?.width ?? 0) };
      this.dataBands.bands.set(key, band);
      this.dataBands.next += band.width + 1;
    }
    const { col } = band;
    this.data.cells.set(cellAddress(col, 0), { value: title, format: { bold: true, color: theme.muted } });
    rows.forEach((r, i) =>
      r.forEach((value, j) => {
        if (value === null || value === "") return;
        // Numbers in the data bands read like the UI: thousands separators.
        const numberFormat = typeof value === "number" ? (Number.isInteger(value) ? "#,##0" : "#,##0.00##") : undefined;
        this.data.cells.set(cellAddress(col + j, i + 1), numberFormat ? { value, format: { numberFormat } } : { value });
      }),
    );
    for (let j = 0; j < width; j++) this.data.colWidths.set(col + j, 110);
    return { col, row: 1, col2: col + width - 1, row2: Math.max(1, rows.length) };
  }

  dataRef(range: RangeRef): string {
    return sheetRef(this.dataSheetName, rangeAddress(range));
  }
}

function mergeSpec(prev: CellSpec | undefined, next: CellSpec): CellSpec {
  if (!prev) return next;
  return {
    ...prev,
    ...next,
    format: {
      ...prev.format,
      ...next.format,
      borders: { ...prev.format?.borders, ...next.format?.borders },
    },
  };
}
