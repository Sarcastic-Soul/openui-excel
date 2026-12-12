/** Data display: Table and EditableTable as real Excel tables, tags, lists. */
import { isElementNode, type ElementNode } from "@openuidev/lang-core";
import type { Box } from "../render/canvas";
import type { PaintScope, SheetPainter } from "../render/scope";
import { buttonStyles, theme, toneOf, tones } from "../render/theme";
import type { CellFormat, CellValue } from "../sheet/types";
import { image } from "./content";
import { asArray, cellValue, elements, iconOf, iconSymbol, inlineText, plainText, str } from "./util";

/** Unique, non-empty header texts, as Excel tables require. */
export function headerTexts(labels: string[]): string[] {
  const seen = new Map<string, number>();
  return labels.map((label, i) => {
    let text = label.trim() || `Column ${i + 1}`;
    const n = seen.get(text.toLowerCase()) ?? 0;
    seen.set(text.toLowerCase(), n + 1);
    if (n) text = `${text} (${n + 1})`;
    return text;
  });
}

/** Number format for a column of numbers: decimals only when some value has them. */
export function numberFormatFor(values: unknown[]): string | undefined {
  const nums = values.filter((v) => typeof v === "number" || (typeof v === "string" && cellValue(v) !== v));
  if (!nums.length || nums.length < values.filter((v) => v != null && v !== "").length) return undefined;
  return nums.some((v) => !Number.isInteger(Number(v))) ? "#,##0.00" : "#,##0";
}

/**
 * One table cell for any value: text and numbers as they are, a Tag in its tone, a Button as a
 * clickable button cell, other elements as their text.
 */
export function inlineCell(scope: PaintScope, value: unknown, col: number, row: number, format: CellFormat = {}): void {
  if (!isElementNode(value)) {
    scope.canvas.cell(col, row, { value: cellValue(Array.isArray(value) ? inlineText(value) : value), format });
    return;
  }
  const p = value.props;
  switch (value.typeName) {
    case "Tag": {
      const tone = tones[toneOf(p.variant)];
      scope.canvas.cell(col, row, { value: inlineText(value), format: { ...format, fill: tone.fill, color: tone.color, hAlign: "Center" } });
      return;
    }
    case "Button":
    case "IconButton": {
      const label = value.typeName === "Button" ? str(p.label) : str(p.name);
      const style = scope.streaming ? buttonStyles.disabled : buttonStyle(p);
      const address = scope.canvas.cell(col, row, { value: value.typeName === "Button" ? label : iconOf(p.icon) || label, format: style });
      scope.clickable(address, label, () => scope.trigger(label, p.action));
      return;
    }
    case "Image":
    case "ImageBlock":
      image(scope, { col, row, width: 1 }, str(p.src), str(p.alt), 1);
      return;
    default:
      scope.canvas.cell(col, row, { value: cellValue(inlineText(value)), format });
  }
}

export function buttonStyle(p: Record<string, unknown>): CellFormat {
  if (p.type === "destructive") return buttonStyles.destructive;
  return buttonStyles[str(p.variant, "primary")] ?? buttonStyles.primary;
}

/** Table(columns: Col[]): an Excel table, one sheet column per Col. */
export const Table: SheetPainter = (node, box, scope) => {
  const cols = elements(node.props.columns).filter((c) => c.typeName === "Col");
  if (!cols.length) return 0;
  const headers = headerTexts(cols.map((c) => str(c.props.label)));
  const data = cols.map((c) => asArray(c.props.data));
  const rowCount = Math.max(0, ...data.map((d) => d.length));
  const { canvas } = scope;
  headers.forEach((h, j) => canvas.cell(box.col + j, box.row, { value: h, format: { bold: true } }));
  if (rowCount === 0) {
    canvas.cell(box.col, box.row + 1, {
      value: scope.pass.tree.isQueryLoading ? "Loading…" : "",
      format: { italic: true, color: theme.faint },
    });
  }
  data.forEach((column, j) => {
    const numberFormat = cols[j].props.type === "string" ? undefined : numberFormatFor(column);
    column.forEach((value, i) => {
      inlineCell(scope.at(`r${i}c${j}`), value, box.col + j, box.row + 1 + i, numberFormat ? { numberFormat } : {});
    });
    // Like AutoFit: widen the column for its longest value (up to a limit), wrap beyond that.
    const texts = [headers[j], ...column.map((v) => (isElementNode(v) ? inlineText(v) : str(v)))];
    const width = canvas.fitColumn(box.col + j, Math.max(...texts.map((t) => t.length)));
    const perLine = Math.max(8, Math.floor((width - 10) / 7));
    column.forEach((value, i) => {
      const text = isElementNode(value) ? "" : str(value);
      if (text.length > perLine) {
        canvas.cell(box.col + j, box.row + 1 + i, { format: { wrap: true, vAlign: "Top" } });
        canvas.rowHeight(box.row + 1 + i, Math.min(120, Math.ceil(text.length / perLine) * 16 + 6));
      }
    });
  });
  const bodyRows = Math.max(1, rowCount);
  const name = canvas.uniqueName(node.statementId ?? scope.key, "tbl_");
  canvas.table(name, { col: box.col, row: box.row, col2: box.col + cols.length - 1, row2: box.row + bodyRows });
  return 1 + bodyRows;
};

/** A Col outside a Table has nothing to show. */
export const Col: SheetPainter = () => 0;

interface EditableColumn {
  type?: string;
  key?: string;
  header?: string;
  options?: { value: string; label: string }[];
}
interface EditableRow {
  id: string;
  values: (string | number)[];
}

/**
 * EditableTable: an Excel table whose body cells are typed into directly. Number, date and select
 * columns get data validation. Changed cells turn yellow; "Save changes" stores the rows under
 * the table's name and sends "Save Changes", as react-ui does.
 */
export const EditableTable: SheetPainter = (node, box, scope) => {
  const columns = asArray<EditableColumn>(node.props.columns);
  if (!columns.length) return 0;
  const name = str(node.props.name);
  const { canvas, view } = scope;
  const stored = view.getFieldValue(name, name) as EditableRow[] | undefined;
  const source = (stored ?? asArray<EditableRow>(node.props.data)).filter((r) => r && typeof r === "object");
  const sourceKey = JSON.stringify(source);
  const [state, setState] = scope.local<{ source: string; base: EditableRow[]; rows: EditableRow[] }>("rows", {
    source: sourceKey,
    base: source,
    rows: source,
  });
  const current = state.source === sourceKey ? state : { source: sourceKey, base: source, rows: source };

  const headers = headerTexts(columns.map((c) => str(c.header ?? c.key)));
  headers.forEach((h, j) => canvas.cell(box.col + j, box.row, { value: h, format: { bold: true } }));
  const bodyRows = Math.max(1, current.rows.length);
  let changed = 0;

  columns.forEach((column, j) => {
    const options = asArray<{ value: string; label: string }>(column.options);
    const range = { col: box.col + j, row: box.row + 1, col2: box.col + j, row2: box.row + bodyRows };
    if (column.type === "number") canvas.validation(range, { rule: { kind: "decimal" }, error: "Enter a number." });
    if (column.type === "date-single") canvas.validation(range, { rule: { kind: "date" }, error: "Enter a date." });
    if (column.type === "select" && options.length) {
      const block = canvas.dataBlock(`${scope.key}/options${j}`, `${name}.${column.key} options`, options.map((o) => [str(o.label)]));
      canvas.validation(range, { rule: { kind: "list", source: `=${canvas.dataRef(block)}`, items: options.map((o) => str(o.label)) } });
    }
    current.rows.forEach((row, i) => {
      const raw = row.values?.[j];
      const display = column.type === "select" ? (options.find((o) => o.value === raw)?.label ?? raw) : raw;
      const before = current.base.find((b) => b.id === row.id)?.values?.[j];
      const dirty = before !== raw;
      if (dirty) changed++;
      const address = canvas.cell(box.col + j, box.row + 1 + i, {
        value: cellValue(display),
        format: {
          ...(dirty ? { fill: "#FFF2CC" } : {}),
          ...(column.type === "date-single" ? { numberFormat: "yyyy-mm-dd" } : {}),
        },
        ...(column.type === "url" && raw ? { link: str(raw) } : {}),
      });
      scope.control(address, (typed) => {
        if (scope.streaming) return;
        const value = fromCell(column, options, typed);
        const rows = current.rows.map((r) =>
          r.id === row.id ? { ...r, values: r.values.map((v, k) => (k === j ? value : v)) } : r,
        );
        setState({ ...current, rows });
      });
    });
  });

  const tableName = canvas.uniqueName(node.statementId ?? scope.key, "tbl_");
  canvas.table(tableName, { col: box.col, row: box.row, col2: box.col + columns.length - 1, row2: box.row + bodyRows });

  const footer = box.row + bodyRows + 1;
  canvas.cell(box.col, footer, {
    value: changed ? `${changed} change${changed === 1 ? "" : "s"}` : "No changes",
    format: { size: 9, color: theme.muted, italic: true },
  });
  const width = Math.max(columns.length, 3);
  const reset = canvas.cell(box.col + width - 2, footer, { value: "Reset", format: scope.streaming ? buttonStyles.disabled : buttonStyles.secondary });
  scope.clickable(reset, "Reset", () => setState({ ...current, rows: current.base }));
  const save = canvas.cell(box.col + width - 1, footer, { value: "Save changes", format: scope.streaming ? buttonStyles.disabled : buttonStyles.primary });
  scope.clickable(save, "Save changes", () => {
    view.setFieldValue(name, "EditableTable", name, current.rows);
    scope.trigger("Save Changes", undefined, name);
    setState({ source: JSON.stringify(current.rows), base: current.rows, rows: current.rows });
  });
  return bodyRows + 2;
};

/** Excel date serial (1900 system) to yyyy-mm-dd. */
export function serialToIso(serial: number): string {
  const ms = Math.round((serial - 25569) * 86400 * 1000);
  return new Date(ms).toISOString().slice(0, 10);
}

/** A typed date cell as yyyy-mm-dd: Excel reports dates as serial numbers. */
export function dateFromCell(value: CellValue): string {
  if (typeof value === "number") return serialToIso(value);
  const s = str(value).trim();
  if (!s) return "";
  const d = new Date(s);
  return Number.isNaN(d.getTime()) ? s : /^\d{4}-\d{2}-\d{2}/.test(s) ? s.slice(0, 10) : d.toISOString().slice(0, 10);
}

function fromCell(column: EditableColumn, options: { value: string; label: string }[], typed: CellValue): string | number {
  switch (column.type) {
    case "number": {
      const n = Number(typed);
      return typed === null || typed === "" || !Number.isFinite(n) ? str(typed) : n;
    }
    case "date-single":
      return dateFromCell(typed);
    case "select": {
      const t = str(typed).toLowerCase();
      return options.find((o) => o.label.toLowerCase() === t || o.value.toLowerCase() === t)?.value ?? str(typed);
    }
    default:
      return str(typed);
  }
}

function tagFormat(variant: unknown): CellFormat {
  const tone = tones[toneOf(variant)];
  return { fill: tone.fill, color: tone.color, hAlign: "Center", size: 10 };
}

export const Tag: SheetPainter = (node, box, scope) => {
  const label = inlineText(node);
  const width = Math.min(box.width, Math.max(1, Math.ceil((label.length * 7 + 16) / theme.defaultColWidth)));
  scope.canvas.span({ ...box, width }, label, tagFormat(node.props.variant));
  return 1;
};

/** Tags one per cell, wrapping onto the next row. */
export const TagBlock: SheetPainter = (node, box, scope) => {
  const tags = asArray(node.props.tags).map((t) => (isElementNode(t) ? inlineText(t) : str(t)));
  if (!tags.length) return 0;
  tags.forEach((t, i) => {
    const col = box.col + (i % box.width);
    const row = box.row + Math.floor(i / box.width);
    scope.canvas.cell(col, row, { value: t, format: tagFormat("neutral") });
  });
  return Math.ceil(tags.length / box.width);
};

export const Icon: SheetPainter = (node, box, scope) => {
  scope.canvas.cell(box.col, box.row, { value: iconSymbol(node.props.name), format: { hAlign: "Center", size: 13 } });
  return 1;
};

interface EntityRow {
  left?: string;
  right?: string;
  rightVariant?: string;
}

/** Two columns: a label and a right-aligned value (a real number when rightVariant is "number"). */
export const EntityList: SheetPainter = (node, box, scope) => {
  const rows = asArray<EntityRow>(node.props.rows);
  const small = node.props.size === "small";
  const header = small ? undefined : (node.props.header as EntityRow | undefined);
  const footer = small ? undefined : (node.props.footer as EntityRow | undefined);
  const rightWidth = Math.min(2, Math.max(1, box.width - 1));
  const leftWidth = Math.max(1, box.width - rightWidth);
  let row = box.row;
  const line = (r: EntityRow, format: CellFormat) => {
    scope.canvas.span({ col: box.col, row, width: leftWidth }, str(r.left), { ...format, wrap: false });
    const value = r.rightVariant === "number" ? cellValue(r.right) : str(r.right);
    const numberFormat = typeof value === "number" ? numberFormatFor([value]) : undefined;
    scope.canvas.span({ col: box.col + leftWidth, row, width: rightWidth }, value, {
      ...format,
      hAlign: "Right",
      wrap: false,
      ...(numberFormat ? { numberFormat } : {}),
    });
    row++;
  };
  const size = small ? 10 : 11;
  if (header) line(header, { bold: true, size, borders: { bottom: { color: theme.ink } } });
  for (const r of rows) line(r ?? {}, { size, borders: { bottom: { color: "#EAEEF2" } } });
  if (footer) line(footer, { bold: true, size, borders: { top: { color: theme.ink } } });
  return row - box.row;
};

/** Numbered (or image) rows with a title, a subtitle, and an optional action button. */
export const ListBlock: SheetPainter = (node, box, scope) => {
  const items = elements(node.props.items);
  let row = box.row;
  items.forEach((item, i) => {
    row += listItem(scope.at(i), item, { ...box, row }, node.props.variant === "image" ? "image" : i + 1);
  });
  return row - box.row;
};

export const ListItem: SheetPainter = (node, box, scope) => listItem(scope, node, box, "•");

function listItem(scope: PaintScope, item: ElementNode, box: Box, marker: number | string): number {
  const p = item.props;
  const { canvas } = scope;
  const img = p.image as { src?: string; alt?: string } | undefined;
  if (marker === "image" && img?.src) image(scope, { ...box, width: 1 }, str(img.src), str(img.alt), 1);
  else canvas.cell(box.col, box.row, { value: typeof marker === "number" ? `${marker}.` : marker === "image" ? "•" : marker, format: { color: theme.muted, hAlign: "Right", vAlign: "Top" } });
  const hasAction = p.action != null || p.actionLabel != null;
  const textWidth = Math.max(1, box.width - 1 - (hasAction ? 1 : 0));
  canvas.span({ col: box.col + 1, row: box.row, width: textWidth }, plainText(str(p.title)), { bold: true });
  if (hasAction) {
    const label = str(p.actionLabel, "Open");
    const address = canvas.cell(box.col + box.width - 1, box.row, {
      value: label,
      format: scope.streaming ? buttonStyles.disabled : buttonStyles.secondary,
    });
    scope.clickable(address, label, () => scope.trigger(str(p.title), p.action));
  }
  if (!p.subtitle) return 1;
  canvas.span({ col: box.col + 1, row: box.row + 1, width: textWidth }, plainText(str(p.subtitle)), { size: 10, color: theme.muted });
  return 2;
}

export const dataPainters = { Table, Col, EditableTable, Tag, TagBlock, Icon, EntityList, ListBlock, ListItem };
