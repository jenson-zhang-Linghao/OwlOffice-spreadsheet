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
  { id: "bubble", label: "气泡图" },
  { id: "combo", label: "柱形折线组合图" },
] as const;

export type ChartKind = typeof CHART_TYPES[number]["id"];
export type ChartDirection = "columns" | "rows";
export type ChartGrouping = "stacked" | "percentStacked";

export function supportsChartAnalysis(kind: ChartKind, grouping?: ChartGrouping): boolean {
  return !grouping && ["column", "line", "area", "scatter", "combo"].includes(kind);
}

export function supportsStacking(kind: ChartKind): boolean {
  return kind === "bar" || kind === "column" || kind === "line" || kind === "area";
}

export function comboColumns(chart: Pick<SheetChart, "columnCount">, count: number): number {
  return Math.max(1, Math.min(chart.columnCount ?? count - 1, count - 1));
}

export function readChartGrouping(kind: ChartKind, value: unknown): ChartGrouping | undefined {
  if (supportsStacking(kind) && (value === "stacked" || value === "percentStacked")) return value;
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
  sizes?: ChartReference;
  sizeCache?: Array<number | null>;
  valueCache?: Array<number | null>;
  categoryCache?: Array<string | number | null>;
}

export interface ChartAxisFormat {
  title?: string;
  numberFormat?: string;
  min?: number;
  max?: number;
}

export const LABEL_KEYS = ["showSeriesName", "showCategory", "showValues", "showPercent", "showBubbleSize"] as const;
export type ChartLabels = Partial<Record<typeof LABEL_KEYS[number], boolean>>;

export function chartLabels(labels?: ChartLabels, kind?: ChartKind): ChartLabels {
  const result: ChartLabels = {};
  for (const key of LABEL_KEYS) {
    if (kind && key === "showPercent" && kind !== "pie" && kind !== "doughnut") continue;
    if (kind && key === "showBubbleSize" && kind !== "bubble") continue;
    if (labels?.[key] === true) result[key] = true;
  }
  return result;
}

export function seriesLabels(format: ChartFormat | undefined, index: number, kind: ChartKind) {
  return chartLabels(format?.series?.[index]?.labels ?? format, kind);
}

// Use chart-level flags for uniform labels and per-series overrides for mixed plots.
export function applyChartLabels(format: ChartFormat, labels: ChartLabels[]) {
  if (!labels.length) return;
  const first = labels[0];
  if (labels.every(item => LABEL_KEYS.every(key => !!item[key] === !!first[key]))) {
    Object.assign(format, chartLabels(first));
  } else {
    const series = format.series ??= [];
    labels.forEach((item, index) => {
      if (LABEL_KEYS.some(key => item[key])) (series[index] ??= {}).labels = chartLabels(item);
    });
  }
}

export interface ChartSeriesFormat {
  labels?: ChartLabels;
  color?: string;
  dash?: string;
  linearTrend?: boolean;
  polynomialOrder?: number;
  showEquation?: boolean;
  showRSquared?: boolean;
  errorPercent?: number;
}

export function isPolynomialOrder(order: unknown): order is number {
  return typeof order === "number" && Number.isInteger(order) && order >= 2 && order <= 6;
}

export function trendOrder(style?: ChartSeriesFormat): number {
  return isPolynomialOrder(style?.polynomialOrder) ? style.polynomialOrder : style?.linearTrend === true ? 1 : 0;
}

export interface ChartFormat extends ChartLabels {
  legendPosition?: "t" | "b" | "l" | "r" | "tr";
  valueAxis?: ChartAxisFormat;
  xAxis?: ChartAxisFormat;
  secondaryAxis?: ChartAxisFormat;
  scatterStyle?: "line" | "lineMarker" | "smooth" | "smoothMarker";
  radarStyle?: "filled" | "standard";
  series?: ChartSeriesFormat[];
}

// Stored separately from editable charts so a deleted chart cannot reappear on save.
export interface PreservedChart {
  bounds: ImageRect;
  xml: string;
  extended: boolean;
  resources: Array<{ id: string; type: string; contentType: string; data: Uint8Array }>;
}

export interface SheetChart extends ChartSource {
  /** Original XLS drawing slot. Chart IDs may be reused after deletion. */
  xlsIndex?: number;
  id: number;
  kind: ChartKind;
  grouping?: ChartGrouping;
  columnCount?: number;
  secondary?: boolean;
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
  sizeRef?: string;
  sizes?: Array<number | null>;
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
export const MAX_XLS_SERIES_POINTS = 32767;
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
  const categories = lanes > 1 && (kind === "scatter" || kind === "bubble" || firstLaneHasLabel);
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

export function resolveChartData(sheet: Sheet, source: ChartSource & { kind?: ChartKind }, findSheet?: ChartSheetLookup): ChartData {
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
  const bubble = source.kind === "bubble";
  const step = bubble ? 2 : 1;
  for (let lane = Number(source.categories); lane + step <= lanes; lane += step) {
    const values = [];
    for (let index = firstIndex; index < points; index += 1) {
      const { ri, ci } = point(lane, index);
      values.push(numericValue(sheet, ri, ci));
    }
    // Keep empty lanes in editable plots so series-specific labels and analysis
    // do not migrate to a different series when a column is cleared temporarily.
    if (!bubble && !(source.kind && supportsChartAnalysis(source.kind)) && values.every(value => value === null)) continue;
    const sizes = bubble ? values.map((_, offset) => {
      const { ri, ci } = point(lane + 1, firstIndex + offset);
      return numericValue(sheet, ri, ci);
    }) : undefined;
    const heading = point(lane, 0);
    const name = source.headers ? display(sheet, heading.ri, heading.ci) : "";
    const seriesIndex = (lane - Number(source.categories)) / step + 1;
    result.series.push({
      name: name || `系列 ${seriesIndex}`,
      unnamedIndex: name ? undefined : seriesIndex,
      titleRef: source.headers ? address(lane, 0) : undefined,
      valueRef: rangeRef(lane),
      ...(sizes && { sizes, sizeRef: rangeRef(lane + 1) }),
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
      ...(binding.sizes || binding.sizeCache ? { sizes: binding.sizes ? cells(binding.sizes, numericValue) : binding.sizeCache } : {}),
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
  const series = data.series.filter((entry) => entry.values.some((value) => value !== null && value > 0));
  const rings = kind === "pie" ? series.slice(0, 1) : series;
  return { ...data, series: rings.map((entry) => ({
    ...entry, values: entry.values.map((value) => value !== null && value > 0 ? value : null),
  })) };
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
      ...(Number.isSafeInteger(chart.xlsIndex) && chart.xlsIndex >= 0 && { xlsIndex: chart.xlsIndex }),
      kind: chart.kind,
      ...(grouping && { grouping }),
      ...(chart.kind === "combo" && Number.isSafeInteger(chart.columnCount) && chart.columnCount > 0 && { columnCount: chart.columnCount }),
      ...(chart.kind === "combo" && chart.secondary === true && { secondary: true }),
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
    const sizes = reference(entry.sizes);
    return {
      ...(title && { title }), ...(values && { values }), ...(categories && { categories }),
      ...(sizes && { sizes }),
      ...(Array.isArray(entry.sizeCache) && { sizeCache: entry.sizeCache.map((point: unknown) =>
        typeof point === "number" && Number.isFinite(point) ? point : null) }),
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
    const title = typeof input.title === "string" ? input.title.trim() : "";
    if (!title && numberFormat === undefined && min === undefined && max === undefined) return undefined;
    return { ...(title && { title }), ...(numberFormat && { numberFormat }), ...(min !== undefined && { min }), ...(max !== undefined && { max }) };
  };
  const legendPosition = format.legendPosition && ["b", "l", "r", "tr"].includes(format.legendPosition) ? format.legendPosition : undefined;
  const valueAxis = axis(format.valueAxis);
  const xAxis = axis(format.xAxis);
  const secondaryAxis = axis(format.secondaryAxis);
  const scatterStyle = ["line", "lineMarker", "smooth", "smoothMarker"].includes(format.scatterStyle ?? "") ? format.scatterStyle : undefined;
  const radarStyle = format.radarStyle === "filled" || format.radarStyle === "standard" ? format.radarStyle : undefined;
  const series = Array.isArray(format.series) ? format.series.map((entry) => ({
    ...(entry?.labels && typeof entry.labels === "object" && { labels: chartLabels(entry.labels) }),
    ...(trendOrder(entry) > 0 && {
      ...(isPolynomialOrder(entry.polynomialOrder) ? { polynomialOrder: entry.polynomialOrder } : { linearTrend: true }),
      ...(entry.showEquation === true && { showEquation: true }),
      ...(entry.showRSquared === true && { showRSquared: true }),
    }),
    ...(entry && Number.isFinite(entry.errorPercent) && entry.errorPercent! > 0 && { errorPercent: entry.errorPercent }),
    ...(entry && /^#[0-9a-f]{6}$/i.test(entry.color ?? "") && { color: entry.color }),
    ...(entry && /^(?:sysDash|sysDot|sysDashDot|sysDashDotDot|dot|dash|lgDash|dashDot|lgDashDot|lgDashDotDot)$/.test(entry.dash ?? "") && { dash: entry.dash }),
  })) : [];
  const result: ChartFormat = {
    ...(secondaryAxis && { secondaryAxis }), ...(scatterStyle && { scatterStyle }), ...(radarStyle && { radarStyle }),
    ...chartLabels(format),
    ...(legendPosition && { legendPosition }), ...(valueAxis && { valueAxis }), ...(xAxis && { xAxis }),
    ...(series.some((entry) => Object.keys(entry).length) && { series }),
  };
  return Object.keys(result).length ? result : undefined;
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
    const sizes = map(binding.sizes);
    return { ...binding, ...(sizes && { sizes }), ...(title && { title }), ...(values && { values }), ...(categories && { categories }) };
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
