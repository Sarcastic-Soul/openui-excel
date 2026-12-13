/**
 * Charts become native Excel charts. Their data goes to the data sheet (one column band per
 * chart, kept across renders), and the chart on the UI sheet points at those cells, so a state
 * change that rewrites the data redraws the chart in Excel itself.
 */
import type { ElementNode } from "@openuidev/lang-core";
import type { Box } from "../render/canvas";
import type { PaintScope, SheetPainter } from "../render/scope";
import { rangeAddress } from "../sheet/address";
import type { CellValue, ChartKind, ChartSpec } from "../sheet/types";
import { asArray, elements, num, str } from "./util";

interface SeriesData {
  name: string;
  values: (number | null)[];
}

const nullableNumber = (v: unknown): number | null => (v == null || v === "" ? null : num(v));

/** Rows needed for a chart `height` in pixels (default about 300px). */
const rowsFor = (height: unknown, fallback = 15) =>
  typeof height === "number" && height > 0 ? Math.max(6, Math.round(height / 20)) : fallback;

/** A category chart: labels down the first column, one column per series. */
function categoryChart(
  scope: PaintScope,
  node: ElementNode,
  box: Box,
  kind: ChartKind,
  labels: string[],
  series: SeriesData[],
  extra: Partial<ChartSpec> = {},
  rows = rowsFor(node.props.height),
): number {
  if (!series.length && !labels.length) return 0;
  const { canvas } = scope;
  // No values yet (a query still running, a stream still arriving): keep the chart's rows but
  // add no chart, so Excel does not draw an empty one with "Series1" legends meanwhile.
  if (!series.some((s) => s.values.some((v) => v !== null))) {
    for (let r = box.row; r < box.row + rows; r++) canvas.rowHeight(r, 20);
    canvas.maxCol = Math.max(canvas.maxCol, box.col + box.width - 1);
    return rows;
  }
  const count = Math.max(labels.length, ...series.map((s) => s.values.length));
  const block: CellValue[][] = [
    ["", ...series.map((s, i) => s.name || `Series ${i + 1}`)],
    ...Array.from({ length: count }, (_, i) => [labels[i] ?? "", ...series.map((s) => s.values[i] ?? null)]),
  ];
  const data = canvas.dataBlock(scope.key, node.statementId ?? node.typeName, block);
  const anchor = { col: box.col, row: box.row, col2: box.col + box.width - 1, row2: box.row + rows - 1 };
  const name = canvas.uniqueName(node.statementId ?? scope.key, "chart_");
  canvas.chart(name, {
    kind,
    anchor: rangeAddress(anchor),
    dataSheet: canvas.dataSheetName,
    source: canvas.dataRef(data),
    series: series.map((s, i) => ({
      name: s.name,
      values: canvas.dataRef({ col: data.col + 1 + i, row: data.row + 1, col2: data.col + 1 + i, row2: data.row + count }),
    })),
    legend: series.length > 1 || kind === "Pie" || kind === "Doughnut" || kind === "BarStacked100",
    cache: { categories: labels.slice(0, count), series: series.map((s) => ({ name: s.name, values: s.values })) },
    ...extra,
  });
  // Keep the rows under the chart at a fixed height so the chart keeps its size.
  for (let r = anchor.row; r <= anchor.row2; r++) canvas.rowHeight(r, 20);
  canvas.maxCol = Math.max(canvas.maxCol, anchor.col2);
  return rows;
}

function seriesOf(node: ElementNode): SeriesData[] {
  return elements(node.props.series)
    .filter((s) => s.typeName === "Series")
    .map((s) => ({ name: str(s.props.category), values: asArray(s.props.values).map(nullableNumber) }));
}

const labelsOf = (node: ElementNode) => asArray(node.props.labels).map((l) => str(l));

const axisTitles = (node: ElementNode) => ({
  ...(node.props.xLabel ? { xTitle: str(node.props.xLabel) } : {}),
  ...(node.props.yLabel ? { yTitle: str(node.props.yLabel) } : {}),
});

export const BarChart: SheetPainter = (node, box, scope) =>
  categoryChart(scope, node, box, node.props.variant === "stacked" ? "ColumnStacked" : "ColumnClustered", labelsOf(node), seriesOf(node), axisTitles(node));

export const HorizontalBarChart: SheetPainter = (node, box, scope) =>
  categoryChart(scope, node, box, node.props.variant === "stacked" ? "BarStacked" : "BarClustered", labelsOf(node), seriesOf(node), axisTitles(node));

/** "natural" draws smoothed lines; "step" has no Excel equivalent and draws straight lines. */
export const LineChart: SheetPainter = (node, box, scope) =>
  categoryChart(scope, node, box, "Line", labelsOf(node), seriesOf(node), {
    ...axisTitles(node),
    ...(node.props.variant === "natural" ? { smooth: true } : {}),
  });

export const AreaChart: SheetPainter = (node, box, scope) =>
  categoryChart(scope, node, box, "Area", labelsOf(node), seriesOf(node), axisTitles(node));

export const RadarChart: SheetPainter = (node, box, scope) =>
  categoryChart(scope, node, box, "Radar", labelsOf(node), seriesOf(node));

/** Pie or doughnut; "semiCircular" draws a full circle (Excel has no half pie). */
export const PieChart: SheetPainter = (node, box, scope) =>
  categoryChart(scope, node, box, node.props.variant === "donut" ? "Doughnut" : "Pie", labelsOf(node), [
    { name: "Value", values: asArray(node.props.values).map(nullableNumber) },
  ]);

/** Excel has no radial bar chart; a doughnut shows the same shares. */
export const RadialChart: SheetPainter = (node, box, scope) =>
  categoryChart(scope, node, box, "Doughnut", labelsOf(node), [
    { name: "Value", values: asArray(node.props.values).map(nullableNumber) },
  ]);

/** One bar split into shares: a 100% stacked bar with one series per label. */
export const SingleStackedBarChart: SheetPainter = (node, box, scope) => {
  const values = asArray(node.props.values).map(nullableNumber);
  const series = labelsOf(node).map((name, i) => ({ name, values: [values[i] ?? null] }));
  return categoryChart(scope, node, box, "BarStacked100", ["Total"], series, {}, 5);
};

/** XY scatter: each series gets an x and a y column on the data sheet. */
export const ScatterChart: SheetPainter = (node, box, scope) => {
  const sets = elements(node.props.datasets)
    .filter((d) => d.typeName === "ScatterSeries")
    .map((d) => ({
      name: str(d.props.name),
      points: elements(d.props.points).map((p) => ({ x: num(p.props.x), y: num(p.props.y) })),
    }));
  if (!sets.length) return 0;
  const { canvas } = scope;
  const rows = 15;
  if (!sets.some((s) => s.points.length)) {
    // No points yet: keep the rows, add no chart (see categoryChart).
    for (let r = box.row; r < box.row + rows; r++) canvas.rowHeight(r, 20);
    canvas.maxCol = Math.max(canvas.maxCol, box.col + box.width - 1);
    return rows;
  }
  const count = Math.max(0, ...sets.map((s) => s.points.length));
  const block: CellValue[][] = [
    sets.flatMap((s) => [`${s.name} x`, `${s.name} y`]),
    ...Array.from({ length: count }, (_, i) => sets.flatMap((s) => [s.points[i]?.x ?? null, s.points[i]?.y ?? null])),
  ];
  const data = canvas.dataBlock(scope.key, node.statementId ?? "ScatterChart", block);
  const anchor = { col: box.col, row: box.row, col2: box.col + box.width - 1, row2: box.row + rows - 1 };
  const col = (i: number) => ({ col: data.col + i, row: data.row + 1, col2: data.col + i, row2: data.row + Math.max(1, sets[Math.floor(i / 2)].points.length) });
  canvas.chart(canvas.uniqueName(node.statementId ?? scope.key, "chart_"), {
    kind: "XYScatter",
    anchor: rangeAddress(anchor),
    dataSheet: canvas.dataSheetName,
    series: sets.map((s, i) => ({ name: s.name, xValues: canvas.dataRef(col(2 * i)), values: canvas.dataRef(col(2 * i + 1)) })),
    legend: sets.length > 1,
    ...axisTitles(node),
    cache: {
      categories: [],
      series: sets.map((s) => ({ name: s.name, values: s.points.map((p) => p.y), x: s.points.map((p) => p.x) })),
    },
  });
  for (let r = anchor.row; r <= anchor.row2; r++) canvas.rowHeight(r, 20);
  return rows;
};

/** Data-only parts of charts draw nothing on their own. */
const nothing: SheetPainter = () => 0;

export const chartPainters = {
  BarChart,
  HorizontalBarChart,
  LineChart,
  AreaChart,
  RadarChart,
  PieChart,
  RadialChart,
  SingleStackedBarChart,
  ScatterChart,
  Series: nothing,
  Slice: nothing,
  ScatterSeries: nothing,
  Point: nothing,
};
