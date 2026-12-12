/**
 * The narrow workbook interface the renderer writes to.
 *
 * The renderer never calls Office.js. It describes the sheet it wants as a WorkbookModel, diffs it
 * against the last one, and hands the difference to a WorkbookPort as a list of SheetOps. A port
 * applies one list as one batch: the Office.js port in one `Excel.run` with one `context.sync`,
 * the in-memory fake by mutating its maps. Both report user edits and selections back.
 */

export type CellValue = string | number | boolean | null;

export interface BorderEdge {
  color: string;
  weight?: "Thin" | "Medium" | "Thick";
  style?: "Continuous" | "Dash" | "Dot";
}

export interface CellFormat {
  bold?: boolean;
  italic?: boolean;
  strike?: boolean;
  underline?: boolean;
  /** Font size in points. */
  size?: number;
  /** Font color, #RRGGBB. */
  color?: string;
  font?: string;
  /** Fill color, #RRGGBB. */
  fill?: string;
  hAlign?: "Left" | "Center" | "Right";
  vAlign?: "Top" | "Center" | "Bottom";
  wrap?: boolean;
  indent?: number;
  numberFormat?: string;
  borders?: { top?: BorderEdge; bottom?: BorderEdge; left?: BorderEdge; right?: BorderEdge };
}

export interface CellSpec {
  /** The value. With a formula, the value the formula gives now (what previews draw). */
  value?: CellValue;
  /** An Excel formula, starting with "=". */
  formula?: string;
  format?: CellFormat;
  /** A hyperlink URL. */
  link?: string;
}

export type ValidationRule =
  /** A dropdown. `source` is a formula reference to the item cells; `items` are their values. */
  | { kind: "list"; source: string; items: string[] }
  | { kind: "decimal" | "wholeNumber"; min?: number; max?: number }
  | { kind: "textLength"; min?: number; max?: number }
  | { kind: "date" }
  | { kind: "custom"; formula: string };

export interface ValidationSpec {
  rule: ValidationRule;
  /** Shown when the cell is selected. */
  prompt?: string;
  /** Shown when a value breaks the rule (Excel's Stop alert). */
  error?: string;
}

export interface TableSpec {
  /** Header row plus body, on the table's sheet. */
  range: string;
  style: string;
}

export type ChartKind =
  | "ColumnClustered"
  | "ColumnStacked"
  | "BarClustered"
  | "BarStacked"
  | "BarStacked100"
  | "Line"
  | "LineMarkers"
  | "Area"
  | "AreaStacked"
  | "Pie"
  | "Doughnut"
  | "Radar"
  | "XYScatter";

export interface ChartSeriesRef {
  name: string;
  /** Range of the values on the data sheet. */
  values: string;
  /** Range of the x values (scatter charts). */
  xValues?: string;
}

export interface ChartSpec {
  kind: ChartKind;
  /** Cell range on the chart's sheet that the chart covers. */
  anchor: string;
  dataSheet: string;
  /** Category charts: the whole data block (header row + label column), series in columns. */
  source?: string;
  /** Scatter charts: one entry per series. */
  series: ChartSeriesRef[];
  xTitle?: string;
  yTitle?: string;
  legend: boolean;
  /** Smooth lines (LineChart "natural"). */
  smooth?: boolean;
  /** The data the ranges hold now, for previews. */
  cache: {
    categories: string[];
    series: { name: string; values: (number | null)[]; x?: number[] }[];
  };
}

export type SheetOp =
  /** Make sure the sheet exists; optionally wipe it (first render). */
  | { op: "sheet"; sheet: string; reset?: boolean; gridlines: boolean; tabColor?: string; activate?: boolean }
  /** Write cells; null clears a cell (contents and format). */
  | { op: "cells"; sheet: string; cells: [address: string, spec: CellSpec | null][] }
  | { op: "merge"; sheet: string; range: string }
  | { op: "unmerge"; sheet: string; range: string }
  /** Width in pixels; null restores the default. */
  | { op: "columnWidth"; sheet: string; col: number; width: number | null }
  /** Height in pixels; null restores the default. */
  | { op: "rowHeight"; sheet: string; row: number; height: number | null }
  | { op: "validation"; sheet: string; range: string; spec: ValidationSpec | null }
  /** Excel's native cell checkboxes (ExcelApi 1.18) over boolean cells. */
  | { op: "checkbox"; sheet: string; range: string; on: boolean }
  | { op: "table"; sheet: string; name: string; spec: TableSpec | null }
  | { op: "chart"; sheet: string; name: string; spec: ChartSpec | null }
  /** A workbook-scoped named item; `ref` like 'OpenUI'!$C$5, null deletes it. */
  | { op: "name"; name: string; ref: string | null };

export interface CellEdit {
  sheet: string;
  address: string;
  value: CellValue;
}

export interface CellSelection {
  sheet: string;
  address: string;
}

export interface WorkbookPort {
  /** Apply the ops as one batch. Batches run one at a time, in call order. */
  apply(ops: SheetOp[]): Promise<void>;
  /** The user changed cells (typed, picked from a dropdown, toggled a checkbox, pasted). */
  onEdit(listener: (edits: CellEdit[]) => void): () => void;
  /** The selection moved (mouse or keyboard). Button cells use it only when `onClick` is missing. */
  onSelect(listener: (selection: CellSelection) => void): () => void;
  /**
   * A single mouse click on a cell (worksheet.onSingleClicked, ExcelApi 1.10). When present,
   * button cells run only on clicks, so arrow keys, Tab and Enter never press a button.
   */
  onClick?(listener: (selection: CellSelection) => void): () => void;
  /** Select a cell, so the next click on the previous one is a new selection. */
  select(sheet: string, address: string): Promise<void>;
  /**
   * The input cells to check after each batch. A port that turns events off while it writes
   * reads them back and reports any value the user typed meanwhile as an edit.
   */
  watch?(sheet: string, addresses: string[]): void;
}
