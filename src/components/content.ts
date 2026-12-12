/** Content: text, headers, markdown, callouts, images (Excel's IMAGE function), code. */
import type { ElementNode } from "@openuidev/lang-core";
import type { Box } from "../render/canvas";
import type { PaintScope, SheetPainter } from "../render/scope";
import { theme, toneOf, tones } from "../render/theme";
import type { CellFormat } from "../sheet/types";
import { asArray, firstLink, isAllBold, plainText, str } from "./util";

const TEXT_SIZES: Record<string, CellFormat> = {
  small: { size: 9, color: theme.muted },
  default: {},
  large: { size: 14 },
  "small-heavy": { size: 9, bold: true },
  "large-heavy": { size: 18, bold: true },
};

/** One line of text, written as a formula when its expression has one. */
export function textLine(scope: PaintScope, node: ElementNode, prop: string, box: Box, format: CellFormat): number {
  const raw = str(node.props[prop]);
  const bold = isAllBold(raw);
  const link = firstLink(raw);
  const address = scope.canvas.span(box, plainText(raw), { ...format, ...(bold ? { bold: true } : {}) }, link ? { link } : {});
  if (!link) scope.liveFormula(node, prop, address);
  return 1;
}

export const TextContent: SheetPainter = (node, box, scope) => {
  if (node.props.text == null || node.props.text === "") return 0;
  return textLine(scope, node, "text", box, TEXT_SIZES[str(node.props.size, "default")] ?? {});
};

export const Label: SheetPainter = (node, box, scope) =>
  textLine(scope, node, "text", box, { bold: true, size: 10, color: theme.muted });

export const CardHeader: SheetPainter = (node, box, scope) => {
  let rows = 0;
  if (node.props.title) rows += textLine(scope, node, "title", box, { bold: true, size: 14 });
  if (node.props.subtitle) {
    rows += textLine(scope, node, "subtitle", { ...box, row: box.row + rows }, { size: 10, color: theme.muted });
  }
  return rows;
};

export const InlineHeader: SheetPainter = (node, box, scope) => {
  let rows = textLine(scope, node, "heading", box, { bold: true, size: 12 });
  if (node.props.description) {
    rows += textLine(scope, node, "description", { ...box, row: box.row + 1 }, { size: 10, color: theme.muted });
  }
  return rows;
};

/** A tinted band in Excel's Good / Bad / Neutral colors, with a colored left edge. */
function banner(scope: PaintScope, node: ElementNode, box: Box, variant: unknown): number {
  const tone = tones[toneOf(variant)];
  let row = box.row;
  const lines = [
    { prop: "title", text: str(node.props.title), bold: true },
    { prop: "description", text: plainText(str(node.props.description)), bold: false },
  ].filter((l) => l.text);
  for (const line of lines) {
    const address = scope.canvas.span({ ...box, row }, line.text, { bold: line.bold, color: tone.color, fill: tone.fill, indent: 1 });
    scope.liveFormula(node, line.prop, address);
    row++;
  }
  const range = { col: box.col, row: box.row, col2: box.col + box.width - 1, row2: row - 1 };
  for (let r = box.row; r < row; r++) scope.canvas.addBorder(box.col, r, "left", { color: tone.edge, weight: "Thick" });
  scope.canvas.decorate(range, { fill: tone.fill });
  return row - box.row;
}

/** Hidden when its `visible` binding is false; a bound one hides itself after 3 seconds. */
export const Callout: SheetPainter = (node, box, scope) => {
  const field = scope.field("visible", node.props.visible, "callout");
  const visible = field.isReactive ? field.value === true || field.value === "true" : true;
  if (!visible) {
    scope.cancelTimer("dismiss");
    return 0;
  }
  if (field.isReactive && !scope.streaming) scope.timer("dismiss", 3000, () => field.setValue(false));
  return banner(scope, node, box, node.props.variant);
};

export const TextCallout: SheetPainter = (node, box, scope) =>
  banner(scope, node, box, node.props.variant ?? "neutral");

/**
 * Markdown as rows: headings, paragraphs, bullets, quotes, code, and pipe tables as real cells.
 * Inline marks are dropped (a cell has one font); a line that is all bold is drawn bold.
 */
export const MarkDownRenderer: SheetPainter = (node, box, scope) => {
  const lines = str(node.props.textMarkdown).replace(/\r/g, "").split("\n");
  let row = box.row;
  let inCode = false;
  let paragraph: string[] = [];
  /** A markdown line as one cell; a link in it makes the cell a hyperlink. */
  const md = (at: Box, text: string, format: CellFormat, prefix = "") => {
    const link = firstLink(text);
    scope.canvas.span(at, prefix + plainText(text), format, link ? { link } : {});
  };
  const flush = () => {
    if (!paragraph.length) return;
    const text = paragraph.join(" ");
    md({ ...box, row }, text, isAllBold(text) ? { bold: true } : {});
    row++;
    paragraph = [];
  };
  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];
    if (/^\s*```/.test(line)) {
      flush();
      inCode = !inCode;
      continue;
    }
    if (inCode) {
      scope.canvas.span({ ...box, row }, line, { font: "Consolas", size: 10, fill: theme.sunk, wrap: false });
      row++;
      continue;
    }
    const heading = /^(#{1,6})\s+(.*)$/.exec(line);
    const bullet = /^(\s*)[-*+]\s+(.*)$/.exec(line);
    const ordered = /^(\s*)(\d+[.)])\s+(.*)$/.exec(line);
    if (heading) {
      flush();
      const level = heading[1].length;
      md({ ...box, row }, heading[2], { bold: true, size: level === 1 ? 16 : level === 2 ? 14 : 12 });
      row++;
    } else if (/^\s*\|.*\|\s*$/.test(line)) {
      flush();
      const tableLines: string[] = [];
      while (i < lines.length && /^\s*\|.*\|\s*$/.test(lines[i])) tableLines.push(lines[i++]);
      i--;
      row += pipeTable(scope, { ...box, row }, tableLines);
      // A blank row under the table, so it does not touch what follows (or the card's edge).
      row++;
    } else if (bullet || ordered) {
      flush();
      const depth = Math.floor(((bullet ?? ordered)![1].length || 0) / 2);
      md({ ...box, row }, bullet ? bullet[2] : ordered![3], { indent: 1 + depth }, bullet ? "•  " : `${ordered![2]}  `);
      row++;
    } else if (/^\s*>/.test(line)) {
      flush();
      md({ ...box, row }, line.replace(/^\s*>\s?/, ""), { italic: true, color: theme.muted, indent: 1 });
      scope.canvas.addBorder(box.col, row, "left", { color: theme.border, weight: "Thick" });
      row++;
    } else if (/^\s*([-*_])\s*\1\s*\1[\s\-*_]*$/.test(line)) {
      flush();
      scope.canvas.decorate({ col: box.col, row, col2: box.col + box.width - 1, row2: row }, { borders: { bottom: { color: theme.border } } });
      scope.canvas.rowHeight(row, 10);
      row++;
    } else if (line.trim() === "") {
      flush();
    } else {
      paragraph.push(line.trim());
    }
  }
  flush();
  const used = row - box.row;
  if (used && node.props.variant && node.props.variant !== "clear") {
    const range = { col: box.col, row: box.row, col2: box.col + box.width - 1, row2: row - 1 };
    scope.canvas.outline(range);
    if (node.props.variant === "sunk") scope.canvas.decorate(range, { fill: theme.sunk });
  }
  return used;
};

/** A markdown pipe table as cells: header row bold with a rule under it. */
function pipeTable(scope: PaintScope, box: Box, lines: string[]): number {
  const rows = lines
    .filter((l) => !/^\s*\|(\s*:?-+:?\s*\|)+\s*$/.test(l))
    .map((l) => l.trim().replace(/^\||\|$/g, "").split("|").map((c) => plainText(c.trim())));
  rows.forEach((cells, r) => {
    const share = Math.max(1, Math.floor(box.width / Math.max(1, cells.length)));
    cells.forEach((text, c) => {
      if (c * share >= box.width) return;
      const width = c === cells.length - 1 ? box.width - c * share : share;
      scope.canvas.span({ col: box.col + c * share, row: box.row + r, width }, text, {
        bold: r === 0,
        borders: r === 0 ? { bottom: { color: theme.ink } } : { bottom: { color: theme.border } },
      });
    });
  });
  return rows.length;
}

const imageFormula = (src: string, alt: string) =>
  `=IMAGE("${src.replace(/"/g, '""')}","${alt.replace(/"/g, '""')}",0)`;

/** An image in merged cells through Excel's IMAGE function (fits the cells, keeps its shape). */
export function image(scope: PaintScope, box: Box, src: string, alt: string, rows = 8): number {
  if (!src) {
    scope.canvas.span(box, alt ? `[image: ${alt}]` : "[image]", { italic: true, color: theme.faint });
    return 1;
  }
  if (!/^https:\/\//i.test(src)) {
    // IMAGE() loads only https URLs; anything else (http, data:, relative) becomes a link.
    const safe = /^http:\/\//i.test(src) ? { link: src } : {};
    scope.canvas.span(box, alt ? `[image: ${alt}]` : "[image]", { italic: true, color: theme.faint, ...(safe.link ? { underline: true } : {}) }, safe);
    return 1;
  }
  scope.canvas.cell(box.col, box.row, {
    formula: imageFormula(src, alt),
    value: alt || src,
    format: { hAlign: "Center", vAlign: "Center" },
  });
  const range = { col: box.col, row: box.row, col2: box.col + box.width - 1, row2: box.row + rows - 1 };
  scope.canvas.merge(range);
  return rows;
}

export const Image: SheetPainter = (node, box, scope) => image(scope, box, str(node.props.src), str(node.props.alt));

export const ImageBlock: SheetPainter = (node, box, scope) =>
  image(scope, box, str(node.props.src), str(node.props.alt));

export const ImageGallery: SheetPainter = (node, box, scope) => {
  const images = asArray<{ src?: string; alt?: string; details?: string }>(node.props.images);
  if (!images.length) return 0;
  const perRow = Math.max(1, Math.min(images.length, Math.floor(box.width / 2)));
  const share = Math.floor(box.width / perRow);
  let row = box.row;
  for (let start = 0; start < images.length; start += perRow) {
    let height = 0;
    images.slice(start, start + perRow).forEach((img, i) => {
      const cell = { col: box.col + i * share, row, width: share };
      let h = image(scope, cell, str(img?.src), str(img?.alt), 6);
      if (img?.details) {
        scope.canvas.span({ ...cell, row: row + h }, str(img.details), { size: 9, color: theme.muted });
        h++;
      }
      height = Math.max(height, h);
    });
    row += height;
  }
  return row - box.row;
};

/** Code in a monospace band, one line per row, the language as a caption. */
export const CodeBlock: SheetPainter = (node, box, scope) => {
  const code = str(node.props.codeString).replace(/\r/g, "").replace(/\n$/, "");
  let row = box.row;
  if (node.props.language) {
    scope.canvas.span({ ...box, row }, str(node.props.language), { size: 9, color: theme.muted, fill: "#EAEEF2" });
    row++;
  }
  for (const line of code.split("\n")) {
    scope.canvas.span({ ...box, row }, line.replace(/\t/g, "  "), {
      font: "Consolas",
      size: 10,
      fill: theme.sunk,
      wrap: false,
    });
    row++;
  }
  return row - box.row;
};

export const contentPainters = {
  TextContent,
  Label,
  CardHeader,
  InlineHeader,
  Callout,
  TextCallout,
  MarkDownRenderer,
  Image,
  ImageBlock,
  ImageGallery,
  CodeBlock,
};
