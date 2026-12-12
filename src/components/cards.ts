/**
 * Card building blocks (Text, IconText, metrics...) and card blocks: a block lays its items out
 * as a grid of outlined boxes. With an `action`, every cell of an item is clickable and the click
 * carries the item's context, as react-ui does.
 */
import { ACTION_STEPS, isElementNode, type ElementNode } from "@openuidev/lang-core";
import type { Box } from "../render/canvas";
import type { PaintScope, SheetPainter } from "../render/scope";
import { theme, toneOf, tones } from "../render/theme";
import { cellAddress } from "../sheet/address";
import type { CellFormat } from "../sheet/types";
import { image } from "./content";
import { cellValue, elements, iconOf, inlineText, plainText, str } from "./util";

const SIZES: Record<string, number> = { xs: 9, sm: 11, md: 13, lg: 16 };

function textBlock(node: ElementNode, box: Box, scope: PaintScope, bold: boolean): number {
  const p = node.props;
  const size = SIZES[str(p.size, "sm")] ?? 11;
  const value = p.variant === "number" ? cellValue(p.value) : plainText(str(p.value));
  scope.liveFormula(node, "value", scope.canvas.span(box, value, { bold, size, ...(p.variant === "number" ? { hAlign: "Left" } : {}) }));
  if (!p.subtext) return 1;
  const sub: CellFormat = { size: 9, color: theme.muted };
  if (p.subtextVariant === "metric") sub.color = str(p.subtext).trim().startsWith("-") ? tones.danger.color : tones.success.color;
  scope.canvas.span({ ...box, row: box.row + 1 }, p.subtextVariant === "number" ? cellValue(p.subtext) : str(p.subtext), sub);
  return 2;
}

export const Text: SheetPainter = (node, box, scope) => textBlock(node, box, scope, false);
export const BoldText: SheetPainter = (node, box, scope) => textBlock(node, box, scope, true);

/** A colored icon cell, then the title and subtitle. */
export const IconText: SheetPainter = (node, box, scope) => {
  const p = node.props;
  const tone = tones[toneOf(p.iconVariant)];
  const { canvas } = scope;
  canvas.cell(box.col, box.row, {
    value: iconOf(p.icon) || "•",
    format: { hAlign: "Center", vAlign: "Center", size: 13, color: tone.color, ...(p.iconVariant && p.iconVariant !== "neutral" ? { fill: tone.fill } : {}) },
  });
  const rest = { col: box.col + 1, row: box.row, width: Math.max(1, box.width - 1) };
  canvas.span(rest, plainText(str(p.title)), { bold: p.bold === true || !p.subtitle });
  if (!p.subtitle) return 1;
  canvas.span({ ...rest, row: box.row + 1 }, plainText(str(p.subtitle)), { size: 9, color: theme.muted });
  return 2;
};

function imageText(node: ElementNode, box: Box, scope: PaintScope, large: boolean): number {
  const p = node.props;
  const imgRows = large ? 3 : 2;
  const imgWidth = large ? Math.min(2, box.width) : 1;
  image(scope, { ...box, width: imgWidth }, str(p.src), str(p.alt), p.subtitle || large ? imgRows : 1);
  const rest = { col: box.col + imgWidth, row: box.row, width: Math.max(1, box.width - imgWidth) };
  scope.canvas.span(rest, plainText(str(p.title)), { bold: p.bold === true, size: large ? 13 : 11 });
  if (p.subtitle) scope.canvas.span({ ...rest, row: box.row + 1 }, plainText(str(p.subtitle)), { size: 9, color: theme.muted });
  return p.subtitle || large ? imgRows : 1;
}

export const ImageText: SheetPainter = (node, box, scope) => imageText(node, box, scope, false);
export const ImageTextLarge: SheetPainter = (node, box, scope) => imageText(node, box, scope, true);

/** The value large, the trend as ▲/▼ in Good/Bad colors, the subtext muted. */
function metric(node: ElementNode, box: Box, scope: PaintScope, previous?: string): number {
  const p = node.props;
  const { canvas } = scope;
  const trend = p.trend as { direction?: string; value?: number } | undefined;
  const valueWidth = trend || previous ? Math.max(1, box.width - 1) : box.width;
  scope.liveFormula(node, "value", canvas.span({ ...box, width: valueWidth }, cellValue(p.value), { bold: true, size: 16, hAlign: "Left" }));
  if (trend) {
    const up = trend.direction === "up";
    canvas.cell(box.col + valueWidth, box.row, {
      value: `${up ? "▲" : "▼"} ${str(trend.value)}%`,
      format: { color: up ? tones.success.color : tones.danger.color, bold: true, size: 10, vAlign: "Center" },
    });
  } else if (previous) {
    canvas.cell(box.col + valueWidth, box.row, { value: previous, format: { strike: true, color: theme.faint, vAlign: "Center" } });
  }
  let rows = 1;
  if (trend && previous) {
    canvas.span({ ...box, row: box.row + rows }, previous, { strike: true, color: theme.faint, size: 10 });
    rows++;
  }
  if (p.subtext) {
    canvas.span({ ...box, row: box.row + rows }, str(p.subtext), { size: 9, color: theme.muted });
    rows++;
  }
  return rows;
}

export const MetricIndicatorInline: SheetPainter = (node, box, scope) => metric(node, box, scope);
export const MetricIndicatorWithStrikethrough: SheetPainter = (node, box, scope) =>
  metric(node, box, scope, node.props.previousValue == null ? undefined : str(node.props.previousValue));

// ─── Card items ───

export const SnippetCardItem: SheetPainter = (node, box, scope) => {
  const { lhs, rhs } = node.props;
  if (!rhs) return scope.paint(lhs, box, "lhs");
  const rhsWidth = Math.min(2, Math.max(1, Math.floor(box.width / 3)));
  const left = scope.paint(lhs, { ...box, width: box.width - rhsWidth }, "lhs");
  const right = scope.paint(rhs, { col: box.col + box.width - rhsWidth, row: box.row, width: rhsWidth }, "rhs");
  return Math.max(left, right);
};

export const OverviewCardItem: SheetPainter = (node, box, scope) =>
  scope.paintColumn([node.props.top, node.props.bottom], box, 0);

export const ContextCardItem: SheetPainter = (node, box, scope) => {
  const p = node.props;
  let row = box.row;
  if (p.bgImageSrc) row += image(scope, { ...box, row }, str(p.bgImageSrc), str(p.bgImageAlt), 4);
  if (isElementNode(p.title)) row += scope.paint(p.title, { ...box, row }, "title");
  else {
    scope.canvas.span({ ...box, row }, plainText(str(p.title)), { bold: true, size: 12 });
    row++;
  }
  if (p.body) {
    scope.canvas.span({ ...box, row }, plainText(str(p.body)), { color: theme.muted });
    row++;
  }
  const used = row - box.row;
  if (p.bgColor === "gray") {
    scope.canvas.decorate({ col: box.col, row: box.row, col2: box.col + box.width - 1, row2: row - 1 }, { fill: theme.sunk });
  }
  return used;
};

export const CompositeCardItem: SheetPainter = (node, box, scope) => {
  const p = node.props;
  const footer = (p.footer ?? {}) as { price?: unknown; button?: unknown };
  let row = box.row;
  row += scope.paint(p.header, { ...box, row }, "header");
  const body = scope.paintColumn(elements(p.body), { ...box, row: row + (row > box.row ? 1 : 0) }, 0);
  if (body) row += body + (row > box.row ? 1 : 0);
  if (footer.price || footer.button) {
    if (row > box.row) row++;
    const buttonWidth = footer.button ? Math.min(2, box.width) : 0;
    const left = scope.paint(footer.price, { ...box, row, width: Math.max(1, box.width - buttonWidth) }, "price");
    const right = footer.button ? scope.paint(footer.button, { col: box.col + box.width - buttonWidth, row, width: buttonWidth }, "button") : 0;
    row += Math.max(left, right, 1);
  }
  return row - box.row;
};

export const VisualCardItem: SheetPainter = (node, box, scope) => {
  const p = node.props;
  let row = box.row;
  if (p.bgImageSrc) row += image(scope, { ...box, row }, str(p.bgImageSrc), str(p.bgImageAlt), 5);
  row += scope.paint(p.tag, { ...box, row }, "tag");
  row += scope.paint(p.body, { ...box, row }, "body");
  return row - box.row;
};

// ─── Card blocks ───

/** react-ui's withItemContext for action plans: the item goes into ToAssistant's context. */
function withItemContext(action: unknown, context: Record<string, unknown>): unknown {
  const plan = action as { steps?: { type: string; context?: unknown }[] } | undefined;
  if (!plan?.steps) return action;
  const clean = Object.fromEntries(Object.entries(context).filter(([, v]) => v !== undefined));
  const suffix = `Selected item: ${JSON.stringify(clean)}`;
  return {
    ...plan,
    steps: plan.steps.map((step) => {
      if (step.type !== ACTION_STEPS.ToAssistant) return step;
      if (step.context == null) return { ...step, context: suffix };
      const existing = typeof step.context === "string" ? step.context : JSON.stringify(step.context);
      return { ...step, context: `${existing}\n${suffix}` };
    }),
  };
}

/** The label and context a click on one item sends, per block type (as react-ui builds them). */
function itemClick(item: ElementNode, index: number): { label: string; context: Record<string, unknown> } {
  const p = item.props;
  const prop = (v: unknown, key: string) => (isElementNode(v) ? (v.props[key] as string | undefined) : undefined);
  const id = p.id as string | undefined;
  switch (item.typeName) {
    case "SnippetCardItem":
      return {
        label: prop(p.lhs, "title") ?? id ?? `Snippet card ${index + 1}`,
        context: { itemIndex: index, itemId: id, itemTitle: prop(p.lhs, "title"), itemSubtitle: prop(p.lhs, "subtitle"), itemValue: prop(p.rhs, "value") },
      };
    case "OverviewCardItem":
      return {
        label: prop(p.top, "title") ?? prop(p.top, "value") ?? id ?? `Overview card ${index + 1}`,
        context: { itemIndex: index, itemId: id, itemTitle: prop(p.top, "title") ?? prop(p.top, "value"), itemValue: prop(p.bottom, "value") },
      };
    default: {
      const title = isElementNode(p.title) ? inlineText(p.title) : (p.title as string | undefined) ?? prop(p.header, "title") ?? prop(p.body, "value");
      return { label: title ?? id ?? `Card ${index + 1}`, context: { itemIndex: index, itemId: id, itemTitle: title } };
    }
  }
}

/** Items in a grid of outlined boxes, rows of equal height. */
const cardBlock: SheetPainter = (node, box, scope) => {
  const items = elements(node.props.items);
  if (!items.length) return 0;
  const perRow = Math.max(1, Math.min(items.length, 4, Math.floor(box.width / 2)));
  const share = Math.floor(box.width / perRow);
  const { canvas } = scope;
  let row = box.row;
  for (let start = 0; start < items.length; start += perRow) {
    const slice = items.slice(start, start + perRow);
    const heights = slice.map((item, i) =>
      scope.paint(item, { col: box.col + i * share, row: row + 1, width: share }, start + i),
    );
    const height = Math.max(1, ...heights) + 2;
    slice.forEach((item, i) => {
      const range = { col: box.col + i * share, row, col2: box.col + (i + 1) * share - 1, row2: row + height - 1 };
      canvas.outline(range);
      if (node.props.action) {
        const { label, context } = itemClick(item, start + i);
        const action = withItemContext(node.props.action, context);
        for (let r = range.row; r <= range.row2; r++) {
          for (let c = range.col; c <= range.col2; c++) {
            const address = cellAddress(c, r);
            if (!canvas.clickables.has(address) && !canvas.controls.has(address)) {
              scope.clickable(address, label, () => scope.trigger(label, action));
            }
          }
        }
      }
    });
    canvas.rowHeight(row, 8);
    canvas.rowHeight(row + height - 1, 8);
    row += height + (start + perRow < items.length ? 1 : 0);
  }
  return row - box.row;
};

export const cardPainters = {
  Text,
  BoldText,
  IconText,
  ImageText,
  ImageTextLarge,
  MetricIndicatorInline,
  MetricIndicatorWithStrikethrough,
  SnippetCardItem,
  SnippetCardBlock: cardBlock,
  OverviewCardItem,
  OverviewCardBlock: cardBlock,
  ContextCardItem,
  ContextCardBlock: cardBlock,
  CompositeCardItem,
  CompositeCardBlock: cardBlock,
  VisualCardItem,
  VisualCardBlock: cardBlock,
};
