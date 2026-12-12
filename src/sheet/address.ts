/** A1-style addresses. Columns and rows are 0-based in code, 1-based in addresses. */

export interface CellRef {
  col: number;
  row: number;
}

export interface RangeRef {
  col: number;
  row: number;
  /** Last column, inclusive. */
  col2: number;
  /** Last row, inclusive. */
  row2: number;
}

export function colName(col: number): string {
  let name = "";
  for (let n = col + 1; n > 0; n = Math.floor((n - 1) / 26)) {
    name = String.fromCharCode(65 + ((n - 1) % 26)) + name;
  }
  return name;
}

export function colIndex(name: string): number {
  let n = 0;
  for (const ch of name.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

export const cellAddress = (col: number, row: number) => `${colName(col)}${row + 1}`;

export function rangeAddress(r: RangeRef): string {
  const a = cellAddress(r.col, r.row);
  return r.col === r.col2 && r.row === r.row2 ? a : `${a}:${cellAddress(r.col2, r.row2)}`;
}

export function parseCell(address: string): CellRef {
  const m = /^\$?([A-Za-z]+)\$?(\d+)$/.exec(address.trim());
  if (!m) throw new Error(`not a cell address: ${address}`);
  return { col: colIndex(m[1]), row: Number(m[2]) - 1 };
}

export function parseRange(address: string): RangeRef {
  const [a, b = a] = address.replace(/^.*!/, "").split(":");
  const p = parseCell(a);
  const q = parseCell(b);
  return {
    col: Math.min(p.col, q.col),
    row: Math.min(p.row, q.row),
    col2: Math.max(p.col, q.col),
    row2: Math.max(p.row, q.row),
  };
}

/** Every cell address in a range, row by row. */
export function cellsOf(address: string): string[] {
  const r = parseRange(address);
  const out: string[] = [];
  for (let row = r.row; row <= r.row2; row++) {
    for (let col = r.col; col <= r.col2; col++) out.push(cellAddress(col, row));
  }
  return out;
}

export const inRange = (cell: CellRef, r: RangeRef) =>
  cell.col >= r.col && cell.col <= r.col2 && cell.row >= r.row && cell.row <= r.row2;

/** A sheet-qualified absolute reference, as formulas and named items use it: 'My Sheet'!$B$3 */
export function sheetRef(sheet: string, address: string): string {
  const abs = address
    .split(":")
    .map((a) => {
      const c = parseCell(a);
      return `$${colName(c.col)}$${c.row + 1}`;
    })
    .join(":");
  return `'${sheet.replace(/'/g, "''")}'!${abs}`;
}

/** A reference the way Excel returns it: =Sheet!$A$1, quotes only when the sheet name needs them. */
export function excelRef(ref: string): string {
  const m = /^=?(?:'((?:[^']|'')+)'|([^'!]+))!(.+)$/.exec(ref);
  if (!m) return ref.startsWith("=") ? ref : `=${ref}`;
  const sheet = (m[1] ?? m[2]).replace(/''/g, "'");
  const plain = /^[A-Za-z_][A-Za-z0-9_.]*$/.test(sheet) && !/^[A-Za-z]{1,3}\d+$/.test(sheet) && !/^[rRcC]\d*$/.test(sheet);
  return `=${plain ? sheet : `'${sheet.replace(/'/g, "''")}'`}!${m[3]}`;
}
