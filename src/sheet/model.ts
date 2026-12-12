/**
 * A whole workbook as the renderer wants it, and the diff between two of them.
 *
 * Each render builds a fresh WorkbookModel. `diffModels(previous, next)` gives the ops that turn
 * the previous sheet into the next one, so a chunk that changes one cell writes one cell, and a
 * table or chart that keeps its name is updated in place.
 */
import { cellsOf, parseRange } from "./address";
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
 * The ops that turn `prev` into `next`. With `prev` null the sheets are reset first and the first
 * sheet (the UI) is activated; no other sheet is ever activated.
 *
 * Order matters to Excel: objects that may sit on old cells (names, charts, tables, validation,
 * checkboxes, merges) go first, then layout and cells, then the objects that need the new cells
 * (merges, tables need their header values, charts their data, names their target).
 */
function hasContent(s: SheetContent): boolean {
  return !!(s.cells.size || s.tables.size || s.charts.size || s.validations.size || s.merges.size || s.checkboxes.size || s.colWidths.size || s.rowHeights.size);
}

/** Whether Table.resize can turn one table range into the other (same top-left and width). */
function resizable(from: string, to: string): boolean {
  const [a, b] = [parseRange(from), parseRange(to)];
  return a.col === b.col && a.row === b.row && a.col2 === b.col2;
}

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

  let first = true;
  for (const [sheet, after] of next.sheets) {
    // The first sheet (the UI) always exists. Others (OpenUI Data) are created only once they
    // have something on them, and then stay.
    const isFirst = first;
    first = false;
    const before = prev?.sheets.get(sheet);
    const wasLive = !!before && (isFirst || hasContent(before));
    if (!wasLive && !isFirst && !hasContent(after)) continue;
    if (!wasLive || before.gridlines !== after.gridlines || before.tabColor !== after.tabColor) {
      writes.push({
        op: "sheet",
        sheet,
        reset: !prev || !wasLive,
        gridlines: after.gridlines,
        ...(after.tabColor ? { tabColor: after.tabColor } : {}),
        ...(!prev && isFirst ? { activate: true } : {}),
      });
    }

    const charts = mapDiff(before?.charts, after.charts);
    for (const name of charts.removed) removals.push({ op: "chart", sheet, name, spec: null });
    const tables = mapDiff(before?.tables, after.tables);
    // A table that goes away, or changes in a way Table.resize cannot do (new top-left or
    // width), is converted to a range and its formats cleared; all its old cells are rewritten.
    const rewrite = new Set<string>();
    const dropTable = (name: string) => {
      removals.push({ op: "table", sheet, name, spec: null });
      for (const a of cellsOf(before!.tables.get(name)!.range)) rewrite.add(a);
    };
    for (const name of tables.removed) dropTable(name);
    for (const [name, spec] of tables.changed) {
      const old = before?.tables.get(name);
      if (old && !resizable(old.range, spec.range)) dropTable(name);
    }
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
    const listed = new Set(cellOps.map(([a]) => a));
    for (const a of rewrite) if (!listed.has(a)) cellOps.push([a, after.cells.get(a) ?? null]);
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
