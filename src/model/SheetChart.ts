import { cellDisplay, isFormula } from "./Cell";
import { CellRange } from "./CellRange";
import { parseHomeRange, shiftStyledRanges } from "./HomeStyles";
import { isTextFormat } from "./NumberFormat";
import type { Sheet } from "./Sheet";
import type { ImageRect } from "./SheetImage";

export const CHART_TYPES = [
  { id: "column", label: "柱形图" },
  { id: "bar", label: "条形图" },
  { id: "line", label: "折线图" },
  { id: "area", label: "面积图" },
  { id: "pie", label: "饼图" },
  { id: "doughnut", label: "圆环图" },
  { id: "scatter", label: "散点图" },
] as const;

export type ChartKind = typeof CHART_TYPES[number]["id"];
export type ChartDirection = "columns" | "rows";

export interface ChartSource {
  ref: string;
  direction: ChartDirection;
  headers: boolean;
  categories: boolean;
}

export interface SheetChart extends ChartSource {
  id: number;
  kind: ChartKind;
  title: string;
  legend: boolean;
  bounds: ImageRect;
}

export interface ChartSeries {
  name: string;
  titleRef?: string;
  valueRef: string;
  values: Array<number | null>;
}

export interface ChartData {
  labels: string[];
  categoryRef?: string;
  categoryNumbers: Array<number | null>;
  series: ChartSeries[];
}

export const CHART_COLORS = ["#20766b", "#4569a5", "#d2783c", "#805898", "#5d833e", "#c34b65", "#4387a0", "#a67b28"];
export const MIN_CHART_WIDTH = 280;
export const MIN_CHART_HEIGHT = 190;
export const MAX_CHART_WIDTH = 1600;
export const MAX_CHART_HEIGHT = 1200;

export function isChartKind(value: unknown): value is ChartKind {
  return CHART_TYPES.some((kind) => kind.id === value);
}

export function parseChartRange(ref: string): CellRange | undefined {
  const range = parseHomeRange(ref.trim().replaceAll("$", ""));
  return range && range.rowCount() * range.colCount() <= 50000 ? range : undefined;
}

export function guessChartSource(sheet: Sheet, range: CellRange, kind?: ChartKind): ChartSource {
  const direction = range.rowCount() === 1 && range.colCount() > 1 ? "rows" : "columns";
  const columns = direction === "columns";
  const lanes = columns ? range.colCount() : range.rowCount();
  const points = columns ? range.rowCount() : range.colCount();
  const point = (lane: number, index: number) => sourceCell(range, direction, lane, index);
  const firstLaneHasLabel = points > 1 && Array.from({ length: points - 1 }, (_, offset) => point(0, offset + 1))
    .some(({ ri, ci }) => !!display(sheet, ri, ci) && numericValue(sheet, ri, ci) === null);
  const categories = lanes > 1 && (kind === "scatter" || firstLaneHasLabel);
  const primaryLane = Number(categories);
  const first = point(primaryLane, 0);
  const headers = points > 1 && !!display(sheet, first.ri, first.ci)
    && numericValue(sheet, first.ri, first.ci) === null;
  return { ref: range.toString(), direction, headers, categories };
}

export function recommendChart(data: ChartData): ChartKind {
  if (data.labels.length > 2 && data.labels.every((label) => /\d{1,4}(?:年|月|[-/])/.test(label))) return "line";
  return data.labels.some((label) => label.length > 12) ? "bar" : "column";
}

export function resolveChartData(sheet: Sheet, source: ChartSource): ChartData {
  const result: ChartData = { labels: [], categoryNumbers: [], series: [] };
  const range = parseChartRange(source.ref);
  if (!range) return result;
  const columns = source.direction === "columns";
  const points = columns ? range.rowCount() : range.colCount();
  const lanes = columns ? range.colCount() : range.rowCount();
  const firstIndex = Number(source.headers);
  if (firstIndex >= points || Number(source.categories) >= lanes) return result;

  const point = (lane: number, index: number) => sourceCell(range, source.direction, lane, index);
  const address = (lane: number, index: number) => {
    const { ri, ci } = point(lane, index);
    return CellRange.cell(ri, ci).toString();
  };
  const rangeRef = (lane: number) => `${address(lane, firstIndex)}:${address(lane, points - 1)}`;

  if (source.categories) result.categoryRef = rangeRef(0);
  for (let index = firstIndex; index < points; index += 1) {
    const { ri, ci } = point(0, index);
    const label = source.categories ? display(sheet, ri, ci) : "";
    result.labels.push(label || String(index - firstIndex + 1));
    result.categoryNumbers.push(source.categories ? numericValue(sheet, ri, ci) : null);
  }
  for (let lane = Number(source.categories); lane < lanes; lane += 1) {
    const values = [];
    for (let index = firstIndex; index < points; index += 1) {
      const { ri, ci } = point(lane, index);
      values.push(numericValue(sheet, ri, ci));
    }
    if (values.every((value) => value === null)) continue;
    const heading = point(lane, 0);
    result.series.push({
      name: (source.headers ? display(sheet, heading.ri, heading.ci) : "") || `系列 ${lane - Number(source.categories) + 1}`,
      titleRef: source.headers ? address(lane, 0) : undefined,
      valueRef: rangeRef(lane),
      values,
    });
  }
  return result;
}

export function chartDataForKind(kind: ChartKind, data: ChartData): ChartData {
  if (kind !== "pie" && kind !== "doughnut") return data;
  const series = data.series.find((entry) => entry.values.some((value) => value !== null && value > 0));
  if (!series) return { ...data, series: [] };
  return { ...data, series: [{ ...series, values: series.values.map((value) => value !== null && value > 0 ? value : null) }] };
}

export function readSheetCharts(value: unknown): SheetChart[] {
  if (!Array.isArray(value)) return [];
  const used = new Set<number>();
  return value.flatMap((chart): SheetChart[] => {
    if (!chart || !Number.isSafeInteger(chart.id) || chart.id < 0 || used.has(chart.id) || !isChartKind(chart.kind)) return [];
    const ref = typeof chart.ref === "string" ? parseChartRange(chart.ref) : undefined;
    if (!ref && chart.ref !== "") return [];
    const bounds = chart.bounds;
    if (!bounds || ![bounds.x, bounds.y, bounds.width, bounds.height]
      .every((size) => typeof size === "number" && Number.isFinite(size))) return [];
    used.add(chart.id);
    return [{
      id: chart.id,
      kind: chart.kind,
      ref: ref?.toString() ?? "",
      direction: chart.direction === "rows" ? "rows" : "columns",
      title: typeof chart.title === "string" ? chart.title : "",
      headers: chart.headers === true,
      categories: chart.categories === true,
      legend: chart.legend !== false,
      bounds: {
        x: Math.max(0, bounds.x), y: Math.max(0, bounds.y),
        width: Math.min(MAX_CHART_WIDTH, Math.max(MIN_CHART_WIDTH, bounds.width)),
        height: Math.min(MAX_CHART_HEIGHT, Math.max(MIN_CHART_HEIGHT, bounds.height)),
      },
    }];
  });
}

export function shiftChartSources(charts: SheetChart[], axis: "row" | "column", index: number, count: number): SheetChart[] {
  return charts.map((chart) => chart.ref
    ? shiftStyledRanges([chart], axis, index, count)[0] ?? { ...chart, ref: "" }
    : chart);
}

function sourceCell(range: CellRange, direction: ChartDirection, lane: number, point: number): { ri: number; ci: number } {
  return direction === "columns"
    ? { ri: range.sri + point, ci: range.sci + lane }
    : { ri: range.sri + lane, ci: range.sci + point };
}

function display(sheet: Sheet, ri: number, ci: number): string {
  return cellDisplay(sheet.getCell(ri, ci), sheet.getCellStyle(ri, ci));
}

function numericValue(sheet: Sheet, ri: number, ci: number): number | null {
  const cell = sheet.getCell(ri, ci);
  if (!cell || isTextFormat(sheet.getCellStyle(ri, ci).numFmt)) return null;
  if (typeof cell.value === "number") return Number.isFinite(cell.value) ? cell.value : null;
  if (isFormula(cell.text)) return null;
  const text = cell.text?.trim();
  const candidate = text ? Number(text) : Number.NaN;
  return Number.isFinite(candidate) ? candidate : null;
}
