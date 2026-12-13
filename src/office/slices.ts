/**
 * How the Office port cuts a batch into requests. Excel on the web refuses a request over 5 MB,
 * and every property set is an entry in the request (about 100 bytes of JSON each), so the port
 * estimates the size of each write and syncs before a slice passes BYTE_BUDGET.
 *
 * Cells are grouped into vertical runs (same column, consecutive rows, same format, plain values)
 * so a run costs one set of format calls plus its values, not one set per cell.
 */
import { parseCell } from "../sheet/address";
import type { BorderEdge, CellFormat, CellSpec } from "../sheet/types";

/** Bytes per request we aim to stay under (a third of Excel on the web's 5 MB limit). */
export const BYTE_BUDGET = 1_500_000;
/** Longest run written as one range. */
export const MAX_RUN_ROWS = 500;
/** JSON bytes of one property set or method call in an Office.js request, roughly. */
const ACTION_BYTES = 110;

export type CellWrite = [string, CellSpec | null];
export interface Run {
  address: string;
  rows: number;
  specs: (CellSpec | null)[];
}

/**
 * Group cell writes into vertical runs. Formulas and links are written one cell at a time;
 * runs stop at MAX_RUN_ROWS. Cells with a top or bottom border are written one at a time too:
 * on a range of several rows Excel's EdgeTop and EdgeBottom are only the outer edges.
 */
export function groupRuns(cells: CellWrite[]): Run[] {
  const key = (spec: CellSpec | null) =>
    spec === null ? "clear" : spec.formula || spec.link || spec.format?.borders?.top || spec.format?.borders?.bottom ? null : JSON.stringify(spec.format ?? {});
  const sorted = [...cells].sort((a, b) => {
    const [x, y] = [parseCell(a[0]), parseCell(b[0])];
    return x.col - y.col || x.row - y.row;
  });
  const runs: (Run & { key: string | null; col: number; row: number })[] = [];
  for (const [address, spec] of sorted) {
    const c = parseCell(address);
    const k = key(spec);
    const last = runs.at(-1);
    if (last && k !== null && last.key === k && last.col === c.col && last.row + last.rows === c.row && last.rows < MAX_RUN_ROWS) {
      last.rows++;
      last.specs.push(spec);
    } else {
      runs.push({ address, rows: 1, specs: [spec], key: k, col: c.col, row: c.row });
    }
  }
  return runs.map(({ address, rows, specs }) => ({ address, rows, specs }));
}

export type BorderIndexName = "EdgeTop" | "EdgeBottom" | "EdgeLeft" | "EdgeRight" | "InsideHorizontal";

/**
 * The borders the Office port sets on a range of `rows` cells in one column that share `format`
 * (null: no line). Excel applies EdgeTop to the first cell, EdgeBottom to the last, EdgeLeft and
 * EdgeRight to every cell, and InsideHorizontal to the lines between the cells. A run never has
 * top or bottom borders (see groupRuns), so the lines inside it are cleared: an old card's bottom
 * edge inside a run that now sits within the card would stay otherwise.
 */
export function rangeBorders(format: CellFormat, rows: number): [BorderIndexName, BorderEdge | null][] {
  const b = format.borders ?? {};
  const settings: [BorderIndexName, BorderEdge | null][] = [
    ["EdgeTop", b.top ?? null],
    ["EdgeBottom", b.bottom ?? null],
    ["EdgeLeft", b.left ?? null],
    ["EdgeRight", b.right ?? null],
  ];
  if (rows > 1) settings.push(["InsideHorizontal", null]);
  return settings;
}

/** Property sets for one range's format (font, fill, alignment, four borders). */
function formatActions(spec: CellSpec | null, rows: number): number {
  if (spec === null) return 3;
  const borders = spec.format?.borders ?? {};
  const sides = ["top", "bottom", "left", "right"] as const;
  // getItem + style for every side, plus color and weight for the sides that have an edge.
  // A run of several rows also clears its inside lines (getItem + style).
  const borderActions = sides.reduce((n, side) => n + (borders[side] ? 4 : 2), 0) + (rows > 1 ? 2 : 0);
  return 1 /* range */ + 1 /* numberFormat */ + 7 /* font */ + 1 /* fill */ + 4 /* alignment, wrap, indent */ + borderActions + 2 /* values, link */;
}

/** Rough request size of writing one run. */
export function estimateBytes(run: Run): number {
  const first = run.specs[0];
  let payload = 0;
  for (const spec of run.specs) {
    const text = spec?.formula ?? (spec?.value == null ? "" : String(spec.value));
    payload += text.length * 1.2 + 16 + (spec?.format?.numberFormat?.length ?? 7) + (spec?.link?.length ?? 0);
  }
  return formatActions(first, run.rows) * ACTION_BYTES + payload;
}

/** A run over the budget split in halves until each part fits (or is one cell). */
function fit(run: Run, budget: number): Run[] {
  if (run.rows === 1 || estimateBytes(run) <= budget) return [run];
  const half = Math.ceil(run.rows / 2);
  const start = parseCell(run.address);
  const second = { address: `${run.address.replace(/\d+$/, "")}${start.row + half + 1}`, rows: run.rows - half, specs: run.specs.slice(half) };
  return [...fit({ address: run.address, rows: half, specs: run.specs.slice(0, half) }, budget), ...fit(second, budget)];
}

/** Runs cut into slices, each estimated under `budget` bytes (a run over it is a slice alone). */
export function sliceRuns(runs: Run[], budget = BYTE_BUDGET): Run[][] {
  const slices: Run[][] = [];
  let current: Run[] = [];
  let size = 0;
  for (const run of runs.flatMap((r) => fit(r, budget))) {
    const bytes = estimateBytes(run);
    if (current.length && size + bytes > budget) {
      slices.push(current);
      current = [];
      size = 0;
    }
    current.push(run);
    size += bytes;
  }
  if (current.length) slices.push(current);
  return slices;
}
