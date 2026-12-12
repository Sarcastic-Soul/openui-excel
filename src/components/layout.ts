/** Layout: Stack, Card, Tabs, Accordion, Steps, Carousel, Separator, Modal. */
import type { SheetPainter } from "../render/scope";
import { theme } from "../render/theme";
import { asArray, elements, str } from "./util";

const GAPS: Record<string, number> = { none: 0, xs: 0, s: 0, m: 1, l: 1, xl: 1, "2xl": 2 };

export const Stack: SheetPainter = (node, box, scope) => {
  const { children, direction, gap } = node.props;
  if (direction === "row") return scope.paintRow(asArray(children), box);
  return scope.paintColumn(asArray(children), box, typeof gap === "string" ? (GAPS[gap] ?? "auto") : "auto");
};

/** A bordered region; "sunk" gets a light fill. Rows and columns of Stack props apply inside. */
export const Card: SheetPainter = (node, box, scope) => {
  const { children, variant, direction } = node.props;
  const inner = { ...box, row: box.row + 1 };
  const used = direction === "row" ? scope.paintRow(asArray(children), inner) : scope.paintColumn(asArray(children), inner);
  if (used === 0 && !asArray(children).length) return 0;
  const height = used + 2;
  const range = { col: box.col, row: box.row, col2: box.col + box.width - 1, row2: box.row + height - 1 };
  if (variant !== "clear") scope.canvas.outline(range);
  if (variant === "sunk") scope.canvas.decorate(range, { fill: theme.sunk });
  scope.canvas.rowHeight(box.row, 8);
  scope.canvas.rowHeight(range.row2, 8);
  return height;
};

/** A strip of tab cells; clicking one shows its content below. The open tab is UI-only state. */
export const Tabs: SheetPainter = (node, box, scope) => {
  const items = elements(node.props.items).filter((i) => i.typeName === "TabItem");
  if (!items.length) return 0;
  const first = str(items[0].props.value);
  const [active, setActive] = scope.local("tab", first);
  const current = items.find((i) => str(i.props.value) === active) ?? items[0];
  const share = Math.max(1, Math.floor(box.width / items.length));
  items.forEach((item, i) => {
    const col = box.col + Math.min(i * share, box.width - 1);
    const width = i === items.length - 1 ? Math.max(1, box.width - i * share) : share;
    const on = item === current;
    const address = scope.canvas.span({ col, row: box.row, width }, str(item.props.trigger), {
      bold: on,
      color: on ? theme.ink : theme.muted,
      fill: on ? "#FFFFFF" : "#F3F3F3",
      hAlign: "Center",
      borders: { bottom: on ? { color: theme.accent, weight: "Thick" } : { color: theme.border } },
    });
    scope.clickable(address, str(item.props.trigger), () => setActive(str(item.props.value)));
  });
  scope.canvas.rowHeight(box.row, 26);
  const used = scope.at(`tab-${str(current.props.value)}`).paintColumn(asArray(current.props.content), {
    ...box,
    row: box.row + 2,
  });
  return 2 + used;
};

export const TabItem: SheetPainter = (node, box, scope) => scope.paintColumn(asArray(node.props.content), box);

/** Header rows that open and close their section (the first one starts open). */
export const Accordion: SheetPainter = (node, box, scope) => {
  const items = elements(node.props.items);
  let row = box.row;
  items.forEach((item, i) => {
    const [open, setOpen] = scope.at(i).local("open", i === 0);
    const address = scope.canvas.span({ ...box, row }, `${open ? "▾" : "▸"}  ${str(item.props.trigger)}`, {
      bold: true,
      fill: theme.sunk,
      borders: { bottom: { color: theme.border } },
    });
    scope.clickable(address, str(item.props.trigger), () => setOpen(!open));
    scope.canvas.rowHeight(row, 24);
    row += 1;
    if (open) row += scope.at(i).paintColumn(asArray(item.props.content), { ...box, row });
  });
  return row - box.row;
};

export const AccordionItem: SheetPainter = (node, box, scope) =>
  Accordion({ ...node, props: { items: [node] } }, box, scope);

export const Steps: SheetPainter = (node, box, scope) => {
  let row = box.row;
  elements(node.props.items).forEach((item, i) => {
    scope.canvas.cell(box.col, row, {
      value: i + 1,
      format: { bold: true, color: "#FFFFFF", fill: theme.accent, hAlign: "Center", vAlign: "Center" },
    });
    scope.canvas.span({ col: box.col + 1, row, width: box.width - 1 }, str(item.props.title), { bold: true });
    row += 1;
    if (item.props.details) {
      scope.canvas.span({ col: box.col + 1, row, width: box.width - 1 }, str(item.props.details), {
        color: theme.muted,
      });
      row += 1;
    }
  });
  return row - box.row;
};

export const StepsItem: SheetPainter = (node, box, scope) => Steps({ ...node, props: { items: [node] } }, box, scope);

/** Slides side by side; a sheet has room for a few at once. */
export const Carousel: SheetPainter = (node, box, scope) => scope.paintRow(asArray(node.props.children), box, 3);

export const Separator: SheetPainter = (node, box, scope) => {
  if (node.props.orientation === "vertical") return 0;
  scope.canvas.decorate(
    { col: box.col, row: box.row, col2: box.col + box.width - 1, row2: box.row },
    { borders: { bottom: { color: theme.border } } },
  );
  scope.canvas.rowHeight(box.row, 10);
  return 1;
};

/**
 * A sheet has no dialogs: an open Modal draws as a framed section where it stands, with a title
 * bar and a ✕ cell that closes it (writes false to its `open` binding).
 */
export const Modal: SheetPainter = (node, box, scope) => {
  const { title, open, children } = node.props;
  const field = scope.field<boolean>(`modal:${scope.key}`, open, "modal");
  if (!field.value) return 0;
  scope.canvas.span({ ...box, width: box.width - 1 }, str(title), {
    bold: true,
    color: "#FFFFFF",
    fill: theme.accent,
    size: 12,
  });
  const close = scope.canvas.cell(box.col + box.width - 1, box.row, {
    value: "✕",
    format: { bold: true, color: "#FFFFFF", fill: theme.accent, hAlign: "Center" },
  });
  scope.clickable(close, "Close", () => field.setValue(false));
  scope.canvas.rowHeight(box.row, 26);
  const used = scope.paintColumn(asArray(children), { ...box, row: box.row + 2 });
  const height = used + 3;
  scope.canvas.outline(
    { col: box.col, row: box.row, col2: box.col + box.width - 1, row2: box.row + height - 1 },
    { color: theme.accent, weight: "Medium" },
  );
  return height;
};

export const layoutPainters = {
  Stack,
  Card,
  Tabs,
  TabItem,
  Accordion,
  AccordionItem,
  Steps,
  StepsItem,
  Carousel,
  Separator,
  Modal,
};
