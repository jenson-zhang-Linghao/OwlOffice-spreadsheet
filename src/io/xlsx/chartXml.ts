import { SaxesParser } from "saxes";
import { CellRange } from "../../model/CellRange";
import type { Sheet } from "../../model/Sheet";
import {
  CHART_COLORS,
  chartDataForKind,
  parseChartRange,
  readChartFormat,
  readChartGrouping,
  resolveChartData,
  type ChartAxisFormat,
  type ChartData,
  type ChartKind,
  type ChartReference,
  type ChartSeries,
  type ChartSeriesBinding,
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

function chartElement(sheet: string, chart: SheetChart, data: ChartData): string {
  const { kind } = chart;
  const series = data.series.map((value, index) => seriesXml(sheet, chart, data, value, index)).join("");
  const ids = '<c:axId val="100"/><c:axId val="200"/>';
  if (kind === "pie" || kind === "doughnut") {
    const hole = kind === "doughnut" ? '<c:holeSize val="52"/>' : "";
    return `<c:${kind}Chart><c:varyColors val="1"/>${series}<c:firstSliceAng val="270"/>${hole}</c:${kind}Chart>`;
  }
  if (kind === "column" || kind === "bar") {
    return `<c:barChart><c:barDir val="${kind === "column" ? "col" : "bar"}"/><c:grouping val="${chart.grouping ?? "clustered"}"/>
      <c:varyColors val="0"/>${series}<c:gapWidth val="95"/>${chart.grouping ? '<c:overlap val="100"/>' : ""}${ids}</c:barChart>`;
  }
  if (kind === "scatter") return `<c:scatterChart><c:scatterStyle val="marker"/>${series}${ids}</c:scatterChart>`;
  if (kind === "radar") return `<c:radarChart><c:radarStyle val="marker"/><c:varyColors val="0"/>${series}${ids}</c:radarChart>`;
  return `<c:${kind}Chart><c:grouping val="standard"/><c:varyColors val="0"/>${series}${ids}</c:${kind}Chart>`;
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
    : ["column", "bar", "area"].includes(kind) ? `<c:spPr>${fill}</c:spPr>` : "";
  const marker = kind === "line" || kind === "scatter" || kind === "radar"
    ? `<c:marker><c:symbol val="circle"/><c:size val="5"/><c:spPr>${fill}</c:spPr></c:marker>` : "";
  const properties = `<c:idx val="${index}"/><c:order val="${index}"/><c:tx>${title}</c:tx>${shape}${marker}`;
  const categorySheet = binding?.categories?.sheet ?? sheet;
  const categoryRef = binding?.categories?.ref || data.categoryRef;
  const labels = series.categoryLabels ?? data.labels;
  if (kind === "scatter") {
    const numbers = series.categoryNumbers ?? data.categoryNumbers;
    const values = numbers.some((value) => value !== null)
      ? numberReference(categorySheet, categoryRef, numbers)
      : numberReference(sheet, undefined, labels.map((_, index) => index + 1));
    return `<c:ser>${properties}<c:xVal>${values}</c:xVal><c:yVal>${dataValues}</c:yVal></c:ser>`;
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

function axes(chart: SheetChart): string {
  const { kind } = chart;
  const bar = kind === "bar";
  const pos = bar ? "l" : "b";
  const valueAxes = (id: number, partner: number, position: string, grid: boolean, format?: ChartAxisFormat) =>
    `<c:valAx><c:axId val="${id}"/><c:scaling><c:orientation val="minMax"/>${axisLimit("max", format?.max)}${axisLimit("min", format?.min)}</c:scaling><c:delete val="0"/><c:axPos val="${position}"/>
    ${grid ? "<c:majorGridlines/>" : ""}<c:numFmt formatCode="${xmlEscape(format?.numberFormat ?? "General")}" sourceLinked="${Number(!format?.numberFormat)}"/><c:tickLblPos val="nextTo"/>
    <c:crossAx val="${partner}"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>`;
  const category = kind === "scatter" ? valueAxes(100, 200, pos, false, chart.format?.xAxis)
    : `<c:catAx><c:axId val="100"/><c:scaling><c:orientation val="${bar ? "maxMin" : "minMax"}"/></c:scaling>
      <c:delete val="0"/><c:axPos val="${pos}"/><c:tickLblPos val="nextTo"/><c:crossAx val="200"/><c:crosses val="autoZero"/>
      <c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/></c:catAx>`;
  const valueFormat = chart.format?.valueAxis ?? (chart.grouping === "percentStacked" ? { numberFormat: "0%" } : undefined);
  return category + valueAxes(200, 100, bar ? "b" : "l", true, valueFormat);
}

function axisLimit(name: "min" | "max", value: number | undefined): string {
  return value === undefined ? "" : `<c:${name} val="${value}"/>`;
}

export function decodeChartXml(xml: string, sheetName: string): (ChartSource & Pick<SheetChart, "kind" | "grouping" | "title" | "legend" | "format">) | undefined {
  const chart = child(parseXml(xml), "chart");
  const plot = child(chart, "plotArea");
  const chartTypes: Record<string, ChartKind> = { lineChart: "line", areaChart: "area", pieChart: "pie", doughnutChart: "doughnut", scatterChart: "scatter", barChart: "column", radarChart: "radar" };
  const types = plot?.children.filter((node) => node.name.endsWith("Chart"));
  if (types?.length !== 1 || !Object.hasOwn(chartTypes, types[0].name)) return undefined;
  const [main] = types;
  const kind = main.name === "barChart" && child(main, "barDir")?.attrs.val === "bar" ? "bar" : chartTypes[main.name];
  const nativeGrouping = child(main, "grouping")?.attrs.val;
  const grouping = readChartGrouping(kind, nativeGrouping);
  if (nativeGrouping && nativeGrouping !== "standard" && nativeGrouping !== "clustered" && !grouping) return undefined;
  const series = main.children.filter((node) => node.name === "ser");
  const bindings = series.map((entry) => readSeriesBinding(entry, kind, sheetName));
  if (!bindings.some((entry) => entry.values || entry.valueCache?.some((point) => point !== null))) return undefined;
  const source = rectangularSource(bindings) ?? { ref: "", direction: "columns", categories: false, headers: false, bindings } as const;
  const legend = child(chart, "legend");
  const valueAxes = plot!.children.filter((node) => node.name === "valAx");
  const xPosition = (node: XmlNode) => ["t", "b"].includes(child(node, "axPos")?.attrs.val ?? "");
  const xAxis = kind === "scatter" ? valueAxes.find(xPosition) ?? valueAxes[0] : undefined;
  const format = readChartFormat({
    legendPosition: child(legend, "legendPos")?.attrs.val,
    xAxis: readAxis(xAxis), valueAxis: readAxis(valueAxes.find((node) => node !== xAxis)),
    series: series.map((entry, index) => readSeriesFormat(entry, index)),
  });
  return { ...source, kind, grouping, legend: !!legend, title: xmlText(child(child(chart, "title"), "tx")).trim(), ...(format && { format }) };
}

function rectangularSource(bindings: ChartSeriesBinding[]): ChartSource | undefined {
  const firstCategory = bindings[0]?.categories?.ref;
  if (bindings.some(({ values, title, categories, name, categoryCache }, index) =>
    !values || values.sheet || title?.sheet || categories?.sheet || categories?.ref !== firstCategory
    || (!title && name && name !== `系列 ${index + 1}`)
    || categoryCache?.some((value, point) => String(value) !== String(point + 1)))) return undefined;
  const valueRanges = bindings.map(({ values }) => parseChartRange(values!.ref)!);
  const categories = firstCategory ? parseChartRange(firstCategory) : undefined;
  const titleRefs = bindings.map(({ title }) => title && parseChartRange(title.ref));
  const visibleSeries = valueRanges.reduce((range, value) => range.union(value));
  const source = [...titleRefs, categories].reduce<CellRange>((range, part) => part ? range.union(part) : range, visibleSeries);
  let direction: ChartSource["direction"] | undefined;
  for (const candidate of ["columns", "rows"] as const) {
    if (isRectangularSeries(source, valueRanges, titleRefs, categories, candidate)) {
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
  const valuesNode = child(entry, kind === "scatter" ? "yVal" : "val");
  const categoriesNode = child(entry, kind === "scatter" ? "xVal" : "cat");
  const values = readRef(valuesNode, sheetName);
  const title = readRef(tx, sheetName);
  const categories = readRef(categoriesNode, sheetName);
  const name = title ? undefined : child(tx, "v")?.text || String(readCache(tx)?.[0] ?? "");
  const valueCache = values ? undefined : readCache(valuesNode)?.map((value) => typeof value === "number" ? value : null);
  const categoryCache = categories ? undefined : readCache(categoriesNode);
  return {
    ...(title && { title }), ...(values && { values }), ...(categories && { categories }),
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
    numberFormat: child(axis, "numFmt")?.attrs.formatCode,
    min: Number(child(scaling, "min")?.attrs.val), max: Number(child(scaling, "max")?.attrs.val),
  };
}

function readSeriesFormat(series: XmlNode, index: number): { color?: string; dash?: string } {
  const shape = child(series, "spPr");
  const line = child(shape, "ln");
  const marker = child(child(series, "marker"), "spPr");
  const fill = child(shape, "solidFill") ?? child(line, "solidFill") ?? child(marker, "solidFill");
  const rgb = child(fill, "srgbClr")?.attrs.val;
  const color = rgb && `#${rgb.toLowerCase()}`;
  const dash = child(line, "prstDash")?.attrs.val;
  return { color: color === CHART_COLORS[index % CHART_COLORS.length] ? undefined : color, dash };
}

function isRectangularSeries(
  source: CellRange, series: CellRange[], titles: Array<CellRange | undefined>, labels: CellRange | undefined, direction: ChartSource["direction"],
): boolean {
  const byColumn = direction === "columns";
  const firstLane = (byColumn ? source.sci : source.sri) + Number(!!labels);
  const minPoint = (byColumn ? source.sri : source.sci) + Number(titles.every((entry) => entry !== undefined));
  const maxPoint = byColumn ? source.eri : source.eci;
  const extent = byColumn ? source.eci : source.eri;
  const expected = (lane: number) => byColumn
    ? new CellRange(minPoint, lane, maxPoint, lane) : new CellRange(lane, minPoint, lane, maxPoint);
  if (labels && !labels.equals(expected(firstLane - 1))) return false;
  if (source.rowCount() < 1 || source.colCount() < 1 || extent - firstLane + 1 !== series.length) return false;
  return series.every((range, index) => {
    const lane = firstLane + index;
    const header = byColumn ? CellRange.cell(minPoint - 1, lane) : CellRange.cell(lane, minPoint - 1);
    return range.equals(expected(lane)) && (!titles[index] || titles[index]!.equals(header));
  });
}
