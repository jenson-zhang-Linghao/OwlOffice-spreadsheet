import { SaxesParser } from "saxes";
import { CellRange } from "../../model/CellRange";
import type { Sheet } from "../../model/Sheet";
import {
  CHART_COLORS,
  applyChartLabels,
  chartLabels,
  LABEL_KEYS,
  chartDataForKind,
  comboColumns,
  parseChartRange,
  readChartFormat,
  readChartGrouping,
  resolveChartData,
  supportsChartAnalysis,
  isPolynomialOrder,
  trendOrder,
  type ChartAxisFormat,
  type ChartData,
  type ChartKind,
  type ChartLabels,
  type ChartReference,
  type ChartSeries,
  type ChartSeriesBinding,
  type ChartSeriesFormat,
  type ChartSheetLookup,
  type ChartSource,
  type SheetChart,
} from "../../model/SheetChart";

export const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
export const PACKAGE_REL = "http://schemas.openxmlformats.org/package/2006/relationships";
export const DRAWING = "http://schemas.openxmlformats.org/drawingml/2006/main";
export const DRAWING_SHEET = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
export const CHART = "http://schemas.openxmlformats.org/drawingml/2006/chart";
export const CHART_META = "hump-office-chart:";

export interface XmlNode {
  name: string;
  attrs: Record<string, string>;
  children: XmlNode[];
  text: string;
}

export function parseXml(xml: string): XmlNode | undefined {
  const stack: XmlNode[] = [];
  let root: XmlNode | undefined;
  const parser = new SaxesParser();
  parser.on("opentag", (tag) => {
    const node = { name: tag.name.split(":").at(-1)!, attrs: tag.attributes, children: [], text: "" };
    if (stack.length) stack.at(-1)!.children.push(node);
    else root = node;
    stack.push(node);
  });
  const addText = (text: string) => { if (stack.length) stack.at(-1)!.text += text; };
  parser.on("text", addText);
  parser.on("cdata", addText);
  parser.on("closetag", () => { stack.pop(); });
  try {
    parser.write(xml).close();
    return root;
  } catch {
    return undefined;
  }
}

export function child(node: XmlNode | undefined, name: string): XmlNode | undefined {
  return node?.children.find((item) => item.name === name);
}

export function xmlText(node: XmlNode | undefined): string {
  return node ? node.text + node.children.map(xmlText).join("") : "";
}

export function xmlEscape(value: string): string {
  return value.replace(/[^\x09\x0a\x0d\x20-\ud7ff\ue000-\ufffd\u{10000}-\u{10ffff}]/gu, "")
    .replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;").replaceAll("'", "&apos;");
}

export function chartXml(sheet: Sheet, chart: SheetChart, findSheet?: ChartSheetLookup): string {
  const data = chartDataForKind(chart.kind, resolveChartData(sheet, chart, findSheet));
  const isCircular = chart.kind === "pie" || chart.kind === "doughnut";
  const legend = chart.legend ? `<c:legend><c:legendPos val="${chart.format?.legendPosition ?? "t"}"/><c:overlay val="0"/></c:legend>` : "";
  const body = chartElement(sheet.name, chart, data);
  const title = chart.title ? `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${xmlEscape(chart.title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>` : "";
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="${CHART}" xmlns:a="${DRAWING}" xmlns:r="${REL}"><c:lang val="zh-CN"/>
<c:chart>${title}<c:autoTitleDeleted val="${Number(!chart.title)}"/><c:plotArea><c:layout/>${body}${isCircular ? "" : axes(chart)}</c:plotArea>
${legend}<c:plotVisOnly val="0"/><c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>`;
}

const LABEL_TAGS = {
  showValues: "showVal", showCategory: "showCatName", showSeriesName: "showSerName",
  showPercent: "showPercent", showBubbleSize: "showBubbleSize",
} as const;

function labelsXml(value: ChartLabels | undefined, kind: ChartKind, override = false): string {
  if (!value) return "";
  const flags = chartLabels(value, kind);
  const tags = Object.entries(LABEL_TAGS).map(([key, tag]) => {
    const checked = flags[key as keyof ChartLabels];
    return checked || override ? `<c:${tag} val="${checked ? 1 : 0}"/>` : "";
  }).join("");
  return tags ? `<c:dLbls>${tags}</c:dLbls>` : "";
}

function readLabels(group: XmlNode | undefined, series: XmlNode, kind: ChartKind): ChartLabels {
  const labels: ChartLabels = {};
  for (const node of [child(group, "dLbls"), child(series, "dLbls")]) {
    if (!node) continue;
    const deleted = child(node, "delete");
    if (deleted && !["0", "false"].includes(deleted.attrs.val)) return {};
    for (const key of LABEL_KEYS) {
      const flag = child(node, LABEL_TAGS[key]);
      if (flag) labels[key] = !["0", "false"].includes(flag.attrs.val);
    }
  }
  return chartLabels(labels, kind);
}

function chartElement(sheet: string, chart: SheetChart, data: ChartData, offset = 0): string {
  const { kind } = chart;
  if (kind === "combo") {
    const split = comboColumns(chart, data.series.length);
    const columns = chartElement(sheet, { ...chart, kind: "column" }, { ...data, series: data.series.slice(0, split) });
    const lines = chartElement(sheet, { ...chart, kind: "line" }, { ...data, series: data.series.slice(split) }, split);
    return columns + lines;
  }
  const series = data.series.map((value, index) => seriesXml(sheet, chart, data, value, index + offset)).join("");
  const labels = labelsXml(chart.format, kind);
  const ids = offset && chart.secondary ? '<c:axId val="300"/><c:axId val="400"/>' : '<c:axId val="100"/><c:axId val="200"/>';
  if (kind === "pie" || kind === "doughnut") {
    const hole = kind === "doughnut" ? '<c:holeSize val="52"/>' : "";
    return `<c:${kind}Chart><c:varyColors val="1"/>${series}${labels}<c:firstSliceAng val="270"/>${hole}</c:${kind}Chart>`;
  }
  if (kind === "column" || kind === "bar") {
    return `<c:barChart><c:barDir val="${kind === "column" ? "col" : "bar"}"/><c:grouping val="${chart.grouping ?? "clustered"}"/>
      <c:varyColors val="0"/>${series}${labels}<c:gapWidth val="95"/>${chart.grouping ? '<c:overlap val="100"/>' : ""}${ids}</c:barChart>`;
  }
  if (kind === "bubble") return `<c:bubbleChart>${series}${labels}<c:sizeRepresents val="area"/>${ids}</c:bubbleChart>`;
  if (kind === "scatter") return `<c:scatterChart><c:scatterStyle val="${chart.format?.scatterStyle ?? "marker"}"/>${series}${labels}${ids}</c:scatterChart>`;
  if (kind === "radar") return `<c:radarChart><c:radarStyle val="${chart.format?.radarStyle ?? "marker"}"/><c:varyColors val="0"/>${series}${labels}${ids}</c:radarChart>`;
  return `<c:${kind}Chart><c:grouping val="${chart.grouping ?? "standard"}"/><c:varyColors val="0"/>${series}${labels}${ids}</c:${kind}Chart>`;
}

function seriesXml(sheet: string, chart: SheetChart, data: ChartData, series: ChartSeries, index: number): string {
  const { kind } = chart;
  const binding = series.binding;
  const nameRef = binding?.title?.ref || series.titleRef;
  const title = nameRef ? stringReference(binding?.title?.sheet ?? sheet, nameRef, [series.name]) : `<c:v>${xmlEscape(series.name)}</c:v>`;
  const dataValues = numberReference(binding?.values?.sheet ?? sheet, binding?.values?.ref || series.valueRef, series.values);
  const style = chart.format?.series?.[index];
  const color = (style?.color ?? CHART_COLORS[index % CHART_COLORS.length]).slice(1).toUpperCase();
  const fill = `<a:solidFill><a:srgbClr val="${color}"/></a:solidFill>`;
  const dash = style?.dash ? `<a:prstDash val="${style.dash}"/>` : "";
  const shape = kind === "line" || kind === "radar" ? `<c:spPr><a:ln>${fill}${dash}</a:ln></c:spPr>`
    : ["column", "bar", "area", "bubble"].includes(kind) ? `<c:spPr>${fill}</c:spPr>` : "";
  const hideMarkers = kind === "scatter" && ["smooth", "line"].includes(chart.format?.scatterStyle ?? "");
  const marker = hideMarkers ? '<c:marker><c:symbol val="none"/></c:marker>' : kind === "line" || kind === "scatter" || kind === "radar"
    ? `<c:marker><c:symbol val="circle"/><c:size val="5"/><c:spPr>${fill}</c:spPr></c:marker>` : "";
  const analysis = supportsChartAnalysis(kind, chart.grouping);
  const order = trendOrder(style);
  const trendType = order > 1 ? `<c:trendlineType val="poly"/><c:order val="${order}"/>` : '<c:trendlineType val="linear"/>';
  const trend = analysis && style && order
    ? `<c:trendline>${trendType}<c:dispRSqr val="${Number(!!style.showRSquared)}"/><c:dispEq val="${Number(!!style.showEquation)}"/></c:trendline>` : "";
  const errors = analysis && style?.errorPercent
    ? `<c:errBars><c:errDir val="y"/><c:errBarType val="both"/><c:errValType val="percentage"/><c:val val="${style.errorPercent}"/></c:errBars>` : "";
  const properties = `<c:idx val="${index}"/><c:order val="${index}"/><c:tx>${title}</c:tx>${shape}${marker}${labelsXml(style?.labels, kind, true)}${trend}${errors}`;
  const categorySheet = binding?.categories?.sheet ?? sheet;
  const categoryRef = binding?.categories?.ref || data.categoryRef;
  const labels = series.categoryLabels ?? data.labels;
  if (kind === "scatter" || kind === "bubble") {
    const numbers = series.categoryNumbers ?? data.categoryNumbers;
    const values = numbers.some((value) => value !== null)
      ? numberReference(categorySheet, categoryRef, numbers)
      : numberReference(sheet, undefined, labels.map((_, index) => index + 1));
    if (kind === "bubble") {
      const sizes = numberReference(binding?.sizes?.sheet ?? sheet, binding?.sizes?.ref || series.sizeRef, series.sizes ?? []);
      return `<c:ser>${properties}<c:xVal>${values}</c:xVal><c:yVal>${dataValues}</c:yVal><c:bubbleSize>${sizes}</c:bubbleSize></c:ser>`;
    }
    const smooth = chart.format?.scatterStyle?.startsWith("smooth") ? '<c:smooth val="1"/>' : "";
    return `<c:ser>${properties}<c:xVal>${values}</c:xVal><c:yVal>${dataValues}</c:yVal>${smooth}</c:ser>`;
  }
  const categories = stringReference(categorySheet, categoryRef, labels);
  return `<c:ser>${properties}<c:cat>${categories}</c:cat><c:val>${dataValues}</c:val></c:ser>`;
}

function numberReference(sheet: string, ref: string | undefined, values: Array<number | null>): string {
  const cache = `<c:formatCode>General</c:formatCode><c:ptCount val="${values.length}"/>${values.map((value, index) =>
    value === null ? "" : `<c:pt idx="${index}"><c:v>${value}</c:v></c:pt>`).join("")}`;
  return ref ? `<c:numRef><c:f>${qualifiedRef(sheet, ref)}</c:f><c:numCache>${cache}</c:numCache></c:numRef>`
    : `<c:numLit>${cache}</c:numLit>`;
}

function stringReference(sheet: string, ref: string | undefined, values: string[]): string {
  const cache = `<c:ptCount val="${values.length}"/>${values.map((value, index) =>
    `<c:pt idx="${index}"><c:v>${xmlEscape(value)}</c:v></c:pt>`).join("")}`;
  return ref ? `<c:strRef><c:f>${qualifiedRef(sheet, ref)}</c:f><c:strCache>${cache}</c:strCache></c:strRef>`
    : `<c:strLit>${cache}</c:strLit>`;
}

function qualifiedRef(sheet: string, ref: string): string {
  const absolute = ref.replace(/([A-Z]+)(\d+)/g, "$$$1$$$2");
  return xmlEscape(`'${sheet.replaceAll("'", "''")}'!${absolute}`);
}

function axisTitle(format?: ChartAxisFormat): string {
  return format?.title
    ? `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${xmlEscape(format.title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>`
    : "";
}

function axes(chart: SheetChart): string {
  const { kind } = chart;
  const bar = kind === "bar";
  const pos = bar ? "l" : "b";
  const valueAxes = (id: number, partner: number, position: string, grid: boolean, format?: ChartAxisFormat) =>
    `<c:valAx><c:axId val="${id}"/><c:scaling><c:orientation val="minMax"/>${axisLimit("max", format?.max)}${axisLimit("min", format?.min)}</c:scaling><c:delete val="0"/><c:axPos val="${position}"/>
    ${grid ? "<c:majorGridlines/>" : ""}${axisTitle(format)}<c:numFmt formatCode="${xmlEscape(format?.numberFormat ?? "General")}" sourceLinked="${Number(!format?.numberFormat)}"/><c:tickLblPos val="nextTo"/>
    <c:crossAx val="${partner}"/><c:crosses val="${position === "r" ? "max" : "autoZero"}"/><c:crossBetween val="between"/></c:valAx>`;
  const category = kind === "scatter" || kind === "bubble" ? valueAxes(100, 200, pos, false, chart.format?.xAxis)
    : `<c:catAx><c:axId val="100"/><c:scaling><c:orientation val="${bar ? "maxMin" : "minMax"}"/></c:scaling>
      <c:delete val="0"/><c:axPos val="${pos}"/>${axisTitle(chart.format?.xAxis)}<c:tickLblPos val="nextTo"/><c:crossAx val="200"/><c:crosses val="autoZero"/>
      <c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/></c:catAx>`;
  const valueFormat = chart.grouping === "percentStacked" ? { numberFormat: "0%", ...chart.format?.valueAxis } : chart.format?.valueAxis;
  const secondary = kind === "combo" && chart.secondary
    ? '<c:catAx><c:axId val="300"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="1"/><c:axPos val="t"/><c:tickLblPos val="none"/><c:crossAx val="400"/><c:crosses val="max"/></c:catAx>'
      + valueAxes(400, 300, "r", false, chart.format?.secondaryAxis)
    : "";
  return category + valueAxes(200, 100, bar ? "b" : "l", true, valueFormat) + secondary;
}

function axisLimit(name: "min" | "max", value: number | undefined): string {
  return value === undefined ? "" : `<c:${name} val="${value}"/>`;
}

export function decodeChartXml(xml: string, sheetName: string, preserveAnalysis?: () => void): (ChartSource & Pick<SheetChart, "kind" | "grouping" | "secondary" | "columnCount" | "title" | "legend" | "format">) | undefined {
  const chart = child(parseXml(xml), "chart");
  const plot = child(chart, "plotArea");
  const chartTypes: Record<string, ChartKind> = { lineChart: "line", areaChart: "area", pieChart: "pie", doughnutChart: "doughnut", scatterChart: "scatter", bubbleChart: "bubble", barChart: "column", radarChart: "radar" };
  const types = plot?.children.filter((node) => node.name.endsWith("Chart"));
  if (!types?.length || types.length > 2) return undefined;
  const combo = types.length === 2;
  const main = combo ? types.find((node) => node.name === "barChart") : types[0];
  const lines = combo ? types.find((node) => node.name === "lineChart") : undefined;
  if (!main || !Object.hasOwn(chartTypes, main.name)) return undefined;
  const horizontal = main.name === "barChart" && child(main, "barDir")?.attrs.val === "bar";
  const nativeGrouping = child(main, "grouping")?.attrs.val;
  const lineGrouping = child(lines, "grouping")?.attrs.val;
  if (combo && (!lines || horizontal || (lineGrouping && lineGrouping !== "standard"))) return undefined;
  const kind = combo ? "combo" : horizontal ? "bar" : chartTypes[main.name];
  const grouping = readChartGrouping(kind, nativeGrouping);
  if (nativeGrouping && nativeGrouping !== "standard" && nativeGrouping !== "clustered" && !grouping) return undefined;
  const columns = main.children.filter((node) => node.name === "ser");
  const series = columns.concat(lines?.children.filter((node) => node.name === "ser") ?? []);
  if (combo && (!columns.length || columns.length === series.length)) return undefined;
  const bindings = series.map((entry) => readSeriesBinding(entry, kind, sheetName));
  if (!bindings.some((entry) => entry.values || entry.valueCache?.some((point) => point !== null))) return undefined;
  if (kind === "bubble" && bindings.some((entry) => !entry.sizes && !entry.sizeCache)) return undefined;
  const source = rectangularSource(bindings) ?? { ref: "", direction: "columns", categories: false, headers: false, bindings } as const;
  const legend = child(chart, "legend");
  const valueAxes = plot!.children.filter((node) => node.name === "valAx");
  const xPosition = (node: XmlNode) => ["t", "b"].includes(child(node, "axPos")?.attrs.val ?? "");
  const numericAxes = kind === "scatter" || kind === "bubble";
  const xAxis = numericAxes ? valueAxes.find(xPosition) ?? valueAxes[0] : child(plot, "catAx") ?? child(plot, "dateAx");
  const valueAxisFor = (group?: XmlNode) => valueAxes.find((axis) =>
    group?.children.some((node) => node.name === "axId" && node.attrs.val === child(axis, "axId")?.attrs.val));
  const primary = numericAxes ? valueAxes.find((node) => node !== xAxis) : valueAxisFor(main) ?? valueAxes[0];
  const lineAxis = valueAxisFor(lines);
  const secondary = lineAxis && lineAxis !== primary ? lineAxis : undefined;
  const labelFormat = { series: series.map((entry, index) => readSeriesFormat(entry, index)) };
  // Preserve the native chart if rebuilding would change its regression model
  // or silently discard a non-percentage, one-sided or horizontal error bar.
  const unsupported = series.some((entry, index) => {
    const trends = entry.children.filter(node => node.name === "trendline");
    const errors = entry.children.filter(node => node.name === "errBars");
    if (!trends.length && !errors.length) return false;
    if (!supportsChartAnalysis(kind, grouping) || trends.length > 1 || errors.length > 1) return true;
    const style = labelFormat.series[index];
    const trend = trends[0];
    if (trend && (!trendOrder(style) || child(trend, "intercept") ||
      ["forward", "backward"].some(key => Number(child(trend, key)?.attrs.val ?? 0) !== 0))) return true;
    return !!errors.length && !(style.errorPercent && style.errorPercent > 0 && Number.isFinite(style.errorPercent));
  });
  if (unsupported) {
    preserveAnalysis?.();
    return;
  }
  applyChartLabels(labelFormat, series.map((entry, index) => readLabels(index < columns.length ? main : lines, entry, kind)));
  const format = readChartFormat({
    legendPosition: child(legend, "legendPos")?.attrs.val,
    xAxis: readAxis(xAxis), valueAxis: readAxis(primary), secondaryAxis: readAxis(secondary),
    radarStyle: child(main, "radarStyle")?.attrs.val,
    scatterStyle: child(main, "scatterStyle")?.attrs.val,
    ...labelFormat,
  });
  const split = combo ? { columnCount: columns.length } : {};
  return { ...source, kind, ...split, ...(secondary && { secondary: true }), grouping, legend: !!legend, title: xmlText(child(child(chart, "title"), "tx")).trim(), ...(format && { format }) };
}

function rectangularSource(bindings: ChartSeriesBinding[]): ChartSource | undefined {
  const firstCategory = bindings[0]?.categories?.ref;
  if (bindings.some(({ values, title, categories, name, categoryCache }, index) =>
    !values || values.sheet || title?.sheet || categories?.sheet || categories?.ref !== firstCategory
    || (!title && name && name !== `系列 ${index + 1}`)
    || categoryCache?.some((value, point) => String(value) !== String(point + 1)))) return undefined;
  const valueRanges = bindings.map(({ values }) => parseChartRange(values!.ref)!);
  if (bindings.some((entry) => entry.sizes?.sheet || entry.sizeCache)) return undefined;
  const sizes = bindings[0].sizes ? bindings.map((entry) => parseChartRange(entry.sizes!.ref)!) : [];
  const categories = firstCategory ? parseChartRange(firstCategory) : undefined;
  const titleRefs = bindings.map(({ title }) => title && parseChartRange(title.ref));
  const visibleSeries = valueRanges.reduce((range, value) => range.union(value));
  const source = [...titleRefs, ...sizes, categories].reduce<CellRange>((range, part) => part ? range.union(part) : range, visibleSeries);
  let direction: ChartSource["direction"] | undefined;
  for (const candidate of ["columns", "rows"] as const) {
    if (isRectangularSeries(source, valueRanges, titleRefs, categories, candidate, sizes)) {
      direction = candidate;
      break;
    }
  }
  if (!direction || !parseChartRange(source.toString())) return undefined;
  return { ref: source.toString(), direction, headers: titleRefs.every(Boolean), categories: !!categories };
}

function readRef(container: XmlNode | undefined, sheetName: string): ChartReference | undefined {
  const qualified = xmlText(child(child(container, "numRef") ?? child(container, "strRef"), "f")).trim();
  const bang = qualified.lastIndexOf("!");
  if (bang < 0) return undefined;
  const name = qualified.slice(0, bang).replace(/^'|'$/g, "").replaceAll("''", "'");
  const ref = parseChartRange(qualified.slice(bang + 1));
  if (!ref || !name || /[\[\]]/.test(name)) return undefined;
  return { ref: ref.toString(), ...(name.toLowerCase() !== sheetName.toLowerCase() && { sheet: name }) };
}

function readSeriesBinding(entry: XmlNode, kind: ChartKind, sheetName: string): ChartSeriesBinding {
  const tx = child(entry, "tx");
  const xy = kind === "scatter" || kind === "bubble";
  const valuesNode = child(entry, xy ? "yVal" : "val");
  const categoriesNode = child(entry, xy ? "xVal" : "cat");
  const sizesNode = kind === "bubble" ? child(entry, "bubbleSize") : undefined;
  const sizes = readRef(sizesNode, sheetName);
  const sizeCache = sizes ? undefined : readCache(sizesNode)?.map((value) => typeof value === "number" ? value : null);
  const values = readRef(valuesNode, sheetName);
  const title = readRef(tx, sheetName);
  const categories = readRef(categoriesNode, sheetName);
  const name = title ? undefined : child(tx, "v")?.text || String(readCache(tx)?.[0] ?? "");
  const valueCache = values ? undefined : readCache(valuesNode)?.map((value) => typeof value === "number" ? value : null);
  const categoryCache = categories ? undefined : readCache(categoriesNode);
  return {
    ...(title && { title }), ...(values && { values }), ...(categories && { categories }),
    ...(sizes && { sizes }), ...(sizeCache && { sizeCache }),
    ...(name && { name }), ...(valueCache && { valueCache }), ...(categoryCache && { categoryCache }),
  };
}

function readCache(container: XmlNode | undefined): Array<number | string | null> | undefined {
  const numeric = child(container, "numLit") ?? child(child(container, "numRef"), "numCache");
  const points = numeric ?? child(container, "strLit") ?? child(child(container, "strRef"), "strCache");
  if (!points) return undefined;
  const count = Math.min(50000, Math.max(0, Number(child(points, "ptCount")?.attrs.val) || 0));
  const result: Array<number | string | null> = Array.from({ length: count }, () => null);
  for (const point of points.children.filter((item) => item.name === "pt")) {
    const index = Number(point.attrs.idx);
    const text = child(point, "v")?.text;
    if (!Number.isInteger(index) || index < 0 || index >= 50000 || text === undefined) continue;
    const value = numeric ? Number(text) : text;
    result[index] = typeof value === "number" && !Number.isFinite(value) ? null : value;
  }
  return Array.from(result, (value) => value ?? null);
}

function readAxis(axis: XmlNode | undefined): ChartAxisFormat | undefined {
  if (!axis) return undefined;
  const scaling = child(axis, "scaling");
  return {
    title: xmlText(child(child(axis, "title"), "tx")).trim(),
    numberFormat: child(axis, "numFmt")?.attrs.formatCode,
    min: Number(child(scaling, "min")?.attrs.val), max: Number(child(scaling, "max")?.attrs.val),
  };
}

function readSeriesFormat(series: XmlNode, index: number): ChartSeriesFormat {
  const shape = child(series, "spPr");
  const line = child(shape, "ln");
  const marker = child(child(series, "marker"), "spPr");
  const fill = child(shape, "solidFill") ?? child(line, "solidFill") ?? child(marker, "solidFill");
  const rgb = child(fill, "srgbClr")?.attrs.val;
  const color = rgb && `#${rgb.toLowerCase()}`;
  const dash = child(line, "prstDash")?.attrs.val;
  const trend = child(series, "trendline");
  const trendType = child(trend, "trendlineType")?.attrs.val;
  const order = Number(child(trend, "order")?.attrs.val);
  const linearTrend = trendType === "linear";
  const polynomialOrder = trendType === "poly" && isPolynomialOrder(order) ? order : undefined;
  const enabled = (node?: XmlNode) => !!node && !["0", "false"].includes(node.attrs.val);
  const showEquation = enabled(child(trend, "dispEq"));
  const showRSquared = enabled(child(trend, "dispRSqr"));
  const errors = child(series, "errBars");
  const errorPercent = child(errors, "errValType")?.attrs.val === "percentage"
    && (child(errors, "errBarType")?.attrs.val ?? "both") === "both"
    && (child(errors, "errDir")?.attrs.val ?? "y") === "y" ? Number(child(errors, "val")?.attrs.val) : undefined;
  return { linearTrend, polynomialOrder, showEquation, showRSquared, errorPercent, color: color === CHART_COLORS[index % CHART_COLORS.length] ? undefined : color, dash };
}

function isRectangularSeries(
  source: CellRange, series: CellRange[], titles: Array<CellRange | undefined>, labels: CellRange | undefined, direction: ChartSource["direction"], sizes: CellRange[],
): boolean {
  const byColumn = direction === "columns";
  const firstLane = (byColumn ? source.sci : source.sri) + Number(!!labels);
  const minPoint = (byColumn ? source.sri : source.sci) + Number(titles.every((entry) => entry !== undefined));
  const maxPoint = byColumn ? source.eri : source.eci;
  const extent = byColumn ? source.eci : source.eri;
  const expected = (lane: number) => byColumn
    ? new CellRange(minPoint, lane, maxPoint, lane) : new CellRange(lane, minPoint, lane, maxPoint);
  if (labels && !labels.equals(expected(firstLane - 1))) return false;
  const step = sizes.length ? 2 : 1;
  if (source.rowCount() < 1 || source.colCount() < 1 || extent - firstLane + 1 !== series.length * step) return false;
  return series.every((range, index) => {
    const lane = firstLane + index * step;
    if (sizes.length && !sizes[index].equals(expected(lane + 1))) return false;
    const header = byColumn ? CellRange.cell(minPoint - 1, lane) : CellRange.cell(lane, minPoint - 1);
    return range.equals(expected(lane)) && (!titles[index] || titles[index]!.equals(header));
  });
}
