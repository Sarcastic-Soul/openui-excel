/**
 * A whole workbook as the renderer wants it, and the diff between two of them.
 *
 * Each render builds a fresh WorkbookModel. `diffModels(previous, next)` gives the ops that turn
 * the previous sheet into the next one, so a chunk that changes one cell writes one cell, and a
 * table or chart that keeps its name is updated in place.
 */
import type { CellSpec, ChartSpec, SheetOp, TableSpec, ValidationSpec } from "./types";

export interface SheetContent {
  cells: Map<string, CellSpec>;
  merges: Set<string>;
  validations: Map<string, ValidationSpec>;
  checkboxes: Set<string>;
  tables: Map<string, TableSpec>;
  charts: Map<string, ChartSpec>;
  colWidths: Map<number, number>;
  rowHeights: Map<number, number>;
  gridlines: boolean;
  tabColor?: string;
}

export interface WorkbookModel {
  /** Sheets in tab order. */
  sheets: Map<string, SheetContent>;
  /** Named items: name -> reference ('Sheet'!$A$1). */
  names: Map<string, string>;
}

export function emptySheet(): SheetContent {
  return {
    cells: new Map(),
    merges: new Set(),
    validations: new Map(),
    checkboxes: new Set(),
    tables: new Map(),
    charts: new Map(),
    colWidths: new Map(),
    rowHeights: new Map(),
    gridlines: false,
  };
}

export const emptyModel = (): WorkbookModel => ({ sheets: new Map(), names: new Map() });

const same = (a: unknown, b: unknown) => a === b || JSON.stringify(a) === JSON.stringify(b);

function mapDiff<K, V>(
  before: Map<K, V> | undefined,
  after: Map<K, V>,
): { removed: K[]; changed: [K, V][] } {
  const removed: K[] = [];
  const changed: [K, V][] = [];
  for (const key of before?.keys() ?? []) if (!after.has(key)) removed.push(key);
  for (const [key, value] of after) {
    if (!before?.has(key) || !same(before.get(key), value)) changed.push([key, value]);
  }
  return { removed, changed };
}

function setDiff<T>(before: Set<T> | undefined, after: Set<T>) {
  return {
    removed: [...(before ?? [])].filter((x) => !after.has(x)),
    added: [...after].filter((x) => !before?.has(x)),
  };
}

/**
 * The ops that turn `prev` into `next`. With `prev` null the sheets are reset first.
 *
 * Order matters to Excel: objects that may sit on old cells (names, charts, tables, validation,
 * checkboxes, merges) go first, then layout and cells, then the objects that need the new cells
 * (merges, tables need their header values, charts their data, names their target).
 */
export function diffModels(prev: WorkbookModel | null, next: WorkbookModel): SheetOp[] {
  const removals: SheetOp[] = [];
  const writes: SheetOp[] = [];
  const objects: SheetOp[] = [];

  const names = mapDiff(prev?.names, next.names);
  for (const name of names.removed) removals.push({ op: "name", name, ref: null });

  for (const [sheet, before] of prev?.sheets ?? []) {
    if (next.sheets.has(sheet)) continue;
    for (const name of before.charts.keys()) removals.push({ op: "chart", sheet, name, spec: null });
    for (const name of before.tables.keys()) removals.push({ op: "table", sheet, name, spec: null });
  }

  for (const [sheet, after] of next.sheets) {
    const before = prev?.sheets.get(sheet);
    if (!before || before.gridlines !== after.gridlines || before.tabColor !== after.tabColor) {
      writes.push({
        op: "sheet",
        sheet,
        reset: !prev,
        gridlines: after.gridlines,
        ...(after.tabColor ? { tabColor: after.tabColor } : {}),
      });
    }

    const charts = mapDiff(before?.charts, after.charts);
    for (const name of charts.removed) removals.push({ op: "chart", sheet, name, spec: null });
    const tables = mapDiff(before?.tables, after.tables);
    for (const name of tables.removed) removals.push({ op: "table", sheet, name, spec: null });
    const validations = mapDiff(before?.validations, after.validations);
    for (const range of validations.removed) removals.push({ op: "validation", sheet, range, spec: null });
    const checkboxes = setDiff(before?.checkboxes, after.checkboxes);
    for (const range of checkboxes.removed) removals.push({ op: "checkbox", sheet, range, on: false });
    const merges = setDiff(before?.merges, after.merges);
    for (const range of merges.removed) removals.push({ op: "unmerge", sheet, range });

    const widths = mapDiff(before?.colWidths, after.colWidths);
    for (const col of widths.removed) writes.push({ op: "columnWidth", sheet, col, width: null });
    for (const [col, width] of widths.changed) writes.push({ op: "columnWidth", sheet, col, width });
    const heights = mapDiff(before?.rowHeights, after.rowHeights);
    for (const row of heights.removed) writes.push({ op: "rowHeight", sheet, row, height: null });
    for (const [row, height] of heights.changed) writes.push({ op: "rowHeight", sheet, row, height });

    const cells = mapDiff(before?.cells, after.cells);
    const cellOps: [string, CellSpec | null][] = [
      ...cells.removed.map((a): [string, null] => [a, null]),
      ...cells.changed,
    ];
    if (cellOps.length) writes.push({ op: "cells", sheet, cells: cellOps });

    for (const range of merges.added) objects.push({ op: "merge", sheet, range });
    for (const [name, spec] of tables.changed) objects.push({ op: "table", sheet, name, spec });
    for (const [name, spec] of charts.changed) objects.push({ op: "chart", sheet, name, spec });
    for (const [range, spec] of validations.changed) objects.push({ op: "validation", sheet, range, spec });
    for (const range of checkboxes.added) objects.push({ op: "checkbox", sheet, range, on: true });
  }

  for (const [name, ref] of names.changed) objects.push({ op: "name", name, ref });
  return [...removals, ...writes, ...objects];
}
