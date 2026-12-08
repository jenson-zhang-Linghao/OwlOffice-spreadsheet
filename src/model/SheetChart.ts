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
  { id: "radar", label: "雷达图" },
] as const;

export type ChartKind = typeof CHART_TYPES[number]["id"];
export type ChartDirection = "columns" | "rows";
export type ChartGrouping = "stacked" | "percentStacked";

export function readChartGrouping(kind: ChartKind, value: unknown): ChartGrouping | undefined {
  if ((kind === "bar" || kind === "column") && (value === "stacked" || value === "percentStacked")) return value;
  return undefined;
}

export interface ChartSource {
  ref: string;
  direction: ChartDirection;
  headers: boolean;
  categories: boolean;
  bindings?: ChartSeriesBinding[];
}

export type ChartSheetLookup = (name: string) => Sheet | undefined;

export interface ChartReference {
  sheet?: string;
  ref: string;
}

export interface ChartSeriesBinding {
  title?: ChartReference;
  values?: ChartReference;
  categories?: ChartReference;
  name?: string;
  valueCache?: Array<number | null>;
  categoryCache?: Array<string | number | null>;
}

export interface ChartAxisFormat {
  numberFormat?: string;
  min?: number;
  max?: number;
}

export interface ChartSeriesFormat {
  color?: string;
  dash?: string;
}

export interface ChartFormat {
  legendPosition?: "t" | "b" | "l" | "r" | "tr";
  valueAxis?: ChartAxisFormat;
  xAxis?: ChartAxisFormat;
  series?: ChartSeriesFormat[];
}

export interface SheetChart extends ChartSource {
  id: number;
  kind: ChartKind;
  grouping?: ChartGrouping;
  title: string;
  legend: boolean;
  bounds: ImageRect;
  format?: ChartFormat;
}

export interface ChartSeries {
  name: string;
  unnamedIndex?: number;
  titleRef?: string;
  valueRef?: string;
  binding?: ChartSeriesBinding;
  categoryLabels?: string[];
  categoryNumbers?: Array<number | null>;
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

export function resolveChartData(sheet: Sheet, source: ChartSource, findSheet?: ChartSheetLookup): ChartData {
  if (source.bindings) return resolveSeriesBindings(sheet, source.bindings, findSheet);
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
    const name = source.headers ? display(sheet, heading.ri, heading.ci) : "";
    const seriesIndex = lane - Number(source.categories) + 1;
    result.series.push({
      name: name || `系列 ${seriesIndex}`,
      unnamedIndex: name ? undefined : seriesIndex,
      titleRef: source.headers ? address(lane, 0) : undefined,
      valueRef: rangeRef(lane),
      values,
    });
  }
  return result;
}

function resolveSeriesBindings(sheet: Sheet, bindings: ChartSeriesBinding[], findSheet?: ChartSheetLookup): ChartData {
  function cells<T>(reference: ChartReference, read: (target: Sheet, ri: number, ci: number) => T): T[] {
    const target = !reference.sheet || reference.sheet.toLowerCase() === sheet.name.toLowerCase()
      ? sheet : findSheet?.(reference.sheet);
    const range = parseChartRange(reference.ref);
    const values: T[] = [];
    if (target && range) range.each((ri, ci) => values.push(read(target, ri, ci)));
    return values;
  }

  const series = bindings.map((binding, index): ChartSeries => {
    const values = binding.values ? cells(binding.values, numericValue) : binding.valueCache ?? [];
    const names = binding.categories ? cells(binding.categories, display) : binding.categoryCache ?? [];
    const numbers = binding.categories ? cells(binding.categories, numericValue) : names.map((value) =>
      typeof value === "number" ? value : null);
    const name = (binding.title && cells(binding.title, display)[0]) || binding.name;
    return {
      binding,
      name: name || `系列 ${index + 1}`,
      unnamedIndex: name ? undefined : index + 1,
      values, categoryNumbers: numbers,
      categoryLabels: Array.from({ length: Math.max(values.length, names.length) }, (_, point) => {
        const name = names[point];
        return name === "" || name == null ? String(point + 1) : String(name);
      }),
    };
  });
  const longest = series.reduce<ChartSeries | undefined>((best, entry) =>
    !best || entry.categoryLabels!.length > best.categoryLabels!.length ? entry : best, undefined);
  return { series, labels: longest?.categoryLabels ?? [], categoryNumbers: longest?.categoryNumbers ?? [] };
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
    const bindings = readBindings(chart.bindings);
    const format = readChartFormat(chart.format);
    const grouping = readChartGrouping(chart.kind, chart.grouping);
    return [{
      id: chart.id,
      kind: chart.kind,
      ...(grouping && { grouping }),
      ref: ref?.toString() ?? "",
      direction: chart.direction === "rows" ? "rows" : "columns",
      title: typeof chart.title === "string" ? chart.title : "",
      headers: chart.headers === true,
      categories: chart.categories === true,
      legend: chart.legend !== false,
      ...(bindings && { bindings }),
      ...(format && { format }),
      bounds: {
        x: Math.max(0, bounds.x), y: Math.max(0, bounds.y),
        width: Math.min(MAX_CHART_WIDTH, Math.max(MIN_CHART_WIDTH, bounds.width)),
        height: Math.min(MAX_CHART_HEIGHT, Math.max(MIN_CHART_HEIGHT, bounds.height)),
      },
    }];
  });
}

function readBindings(value: unknown): ChartSeriesBinding[] | undefined {
  if (!Array.isArray(value) || !value.length) return undefined;
  const reference = (input: unknown): ChartReference | undefined => {
    if (!input || typeof input !== "object" || !("ref" in input) || typeof input.ref !== "string") return undefined;
    const ref = parseChartRange(input.ref);
    if (!ref && input.ref !== "") return undefined;
    return { ref: ref?.toString() ?? "", ...("sheet" in input && typeof input.sheet === "string" && { sheet: input.sheet }) };
  };
  return value.filter((entry) => entry && typeof entry === "object").map((entry) => {
    const title = reference(entry.title);
    const values = reference(entry.values);
    const categories = reference(entry.categories);
    return {
      ...(title && { title }), ...(values && { values }), ...(categories && { categories }),
      ...(typeof entry.name === "string" && { name: entry.name }),
      ...(Array.isArray(entry.valueCache) && { valueCache: entry.valueCache.map((point: unknown) =>
        typeof point === "number" && Number.isFinite(point) ? point : null) }),
      ...(Array.isArray(entry.categoryCache) && { categoryCache: entry.categoryCache.map((point: unknown) =>
        typeof point === "string" || (typeof point === "number" && Number.isFinite(point)) ? point : null) }),
    };
  });
}

export function readChartFormat(value: unknown): ChartFormat | undefined {
  if (!value || typeof value !== "object") return undefined;
  const format = value as ChartFormat;
  const axis = (input?: ChartAxisFormat): ChartAxisFormat | undefined => {
    if (!input || typeof input !== "object") return undefined;
    const numberFormat = typeof input.numberFormat === "string" && input.numberFormat !== "General" ? input.numberFormat : undefined;
    const min = Number.isFinite(input.min) ? input.min : undefined;
    const max = Number.isFinite(input.max) ? input.max : undefined;
    if (numberFormat === undefined && min === undefined && max === undefined) return undefined;
    return { ...(numberFormat && { numberFormat }), ...(min !== undefined && { min }), ...(max !== undefined && { max }) };
  };
  const legendPosition = format.legendPosition && ["b", "l", "r", "tr"].includes(format.legendPosition) ? format.legendPosition : undefined;
  const valueAxis = axis(format.valueAxis);
  const xAxis = axis(format.xAxis);
  const series = Array.isArray(format.series) ? format.series.map((entry) => ({
    ...(entry && /^#[0-9a-f]{6}$/i.test(entry.color ?? "") && { color: entry.color }),
    ...(entry && /^(?:sysDash|sysDot|sysDashDot|sysDashDotDot|dot|dash|lgDash|dashDot|lgDashDot|lgDashDotDot)$/.test(entry.dash ?? "") && { dash: entry.dash }),
  })) : [];
  if (!legendPosition && !valueAxis && !xAxis && !series.some((entry) => entry.color || entry.dash)) return undefined;
  return {
    ...(legendPosition && { legendPosition }), ...(valueAxis && { valueAxis }), ...(xAxis && { xAxis }),
    ...(series.some((entry) => entry.color || entry.dash) && { series }),
  };
}

export function mapChartReferences(
  chart: SheetChart, update: (reference: ChartReference) => ChartReference,
): SheetChart {
  if (!chart.bindings) return chart;
  let changed = false;
  const map = (reference?: ChartReference) => {
    if (!reference) return undefined;
    const next = update(reference);
    changed ||= next !== reference;
    return next;
  };
  const bindings = chart.bindings.map((binding) => {
    const title = map(binding.title);
    const values = map(binding.values);
    const categories = map(binding.categories);
    return { ...binding, ...(title && { title }), ...(values && { values }), ...(categories && { categories }) };
  });
  return changed ? { ...chart, bindings } : chart;
}

export function shiftChartSources(
  worksheets: readonly Sheet[], sheet: Sheet, axis: "row" | "column", index: number, count: number,
): Map<Sheet, SheetChart[]> {
  const previous = new Map<Sheet, SheetChart[]>();
  const editedName = sheet.name.toLowerCase();
  for (const owner of worksheets) {
    const next = owner.charts.map((chart) => {
      if (chart.bindings) {
        return mapChartReferences(chart, (reference) => {
          if (!reference.ref || (reference.sheet ? reference.sheet.toLowerCase() !== editedName : owner !== sheet)) return reference;
          const ref = shiftStyledRanges([reference], axis, index, count)[0]?.ref ?? "";
          return ref === reference.ref ? reference : { ...reference, ref };
        });
      }
      if (owner !== sheet || !chart.ref) return chart;
      const ref = shiftStyledRanges([chart], axis, index, count)[0]?.ref ?? "";
      return ref === chart.ref ? chart : { ...chart, ref };
    });
    if (next.some((chart, position) => chart !== owner.charts[position])) {
      previous.set(owner, owner.charts);
      owner.charts = next;
    }
  }
  return previous;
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
