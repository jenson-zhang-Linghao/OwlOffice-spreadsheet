import { SaxesParser } from "saxes";
import { CellRange } from "../../model/CellRange";
import type { Sheet } from "../../model/Sheet";
import {
  CHART_COLORS,
  chartDataForKind,
  parseChartRange,
  resolveChartData,
  type ChartData,
  type ChartKind,
  type ChartSeries,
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

export function chartXml(sheet: Sheet, chart: SheetChart): string {
  const data = chartDataForKind(chart.kind, resolveChartData(sheet, chart));
  const isCircular = chart.kind === "pie" || chart.kind === "doughnut";
  const legend = chart.legend ? '<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>' : "";
  const body = chartElement(sheet.name, chart.kind, data);
  const title = chart.title ? `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${xmlEscape(chart.title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>` : "";
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="${CHART}" xmlns:a="${DRAWING}" xmlns:r="${REL}"><c:lang val="zh-CN"/>
<c:chart>${title}<c:autoTitleDeleted val="${Number(!chart.title)}"/><c:plotArea><c:layout/>${body}${isCircular ? "" : axes(chart.kind)}</c:plotArea>
${legend}<c:plotVisOnly val="0"/><c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>`;
}

function chartElement(sheet: string, kind: ChartKind, data: ChartData): string {
  const series = data.series.map((value, index) => seriesXml(sheet, kind, data, value, index)).join("");
  const ids = '<c:axId val="100"/><c:axId val="200"/>';
  if (kind === "pie" || kind === "doughnut") {
    const hole = kind === "doughnut" ? '<c:holeSize val="52"/>' : "";
    return `<c:${kind}Chart><c:varyColors val="1"/>${series}<c:firstSliceAng val="270"/>${hole}</c:${kind}Chart>`;
  }
  if (kind === "column" || kind === "bar") {
    return `<c:barChart><c:barDir val="${kind === "column" ? "col" : "bar"}"/><c:grouping val="clustered"/>
      <c:varyColors val="0"/>${series}<c:gapWidth val="95"/>${ids}</c:barChart>`;
  }
  if (kind === "scatter") return `<c:scatterChart><c:scatterStyle val="marker"/>${series}${ids}</c:scatterChart>`;
  return `<c:${kind}Chart><c:grouping val="standard"/><c:varyColors val="0"/>${series}${ids}</c:${kind}Chart>`;
}

function seriesXml(sheet: string, kind: ChartKind, data: ChartData, series: ChartSeries, index: number): string {
  const title = series.titleRef ? stringReference(sheet, series.titleRef, [series.name]) : `<c:v>${xmlEscape(series.name)}</c:v>`;
  const dataValues = numberReference(sheet, series.valueRef, series.values);
  const color = CHART_COLORS[index % CHART_COLORS.length].slice(1).toUpperCase();
  const fill = `<a:solidFill><a:srgbClr val="${color}"/></a:solidFill>`;
  const shape = kind === "line" ? `<c:spPr><a:ln>${fill}</a:ln></c:spPr>`
    : ["column", "bar", "area"].includes(kind) ? `<c:spPr>${fill}</c:spPr>` : "";
  const marker = kind === "line" || kind === "scatter" ? `<c:marker><c:symbol val="circle"/><c:size val="5"/><c:spPr>${fill}</c:spPr></c:marker>` : "";
  const properties = `<c:idx val="${index}"/><c:order val="${index}"/><c:tx>${title}</c:tx>${shape}${marker}`;
  if (kind === "scatter") {
    const values = data.categoryNumbers.some((value) => value !== null)
      ? numberReference(sheet, data.categoryRef, data.categoryNumbers)
      : numberReference(sheet, undefined, data.labels.map((_, index) => index + 1));
    return `<c:ser>${properties}<c:xVal>${values}</c:xVal><c:yVal>${dataValues}</c:yVal></c:ser>`;
  }
  const categories = stringReference(sheet, data.categoryRef, data.labels);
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

function axes(kind: ChartKind): string {
  const bar = kind === "bar";
  const pos = bar ? "l" : "b";
  const valueAxes = (id: number, partner: number, position: string, grid: boolean) =>
    `<c:valAx><c:axId val="${id}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${position}"/>
    ${grid ? "<c:majorGridlines/>" : ""}<c:numFmt formatCode="General" sourceLinked="1"/><c:tickLblPos val="nextTo"/>
    <c:crossAx val="${partner}"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>`;
  const category = kind === "scatter" ? valueAxes(100, 200, pos, false)
    : `<c:catAx><c:axId val="100"/><c:scaling><c:orientation val="${bar ? "maxMin" : "minMax"}"/></c:scaling>
      <c:delete val="0"/><c:axPos val="${pos}"/><c:tickLblPos val="nextTo"/><c:crossAx val="200"/><c:crosses val="autoZero"/>
      <c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/></c:catAx>`;
  return category + valueAxes(200, 100, bar ? "b" : "l", true);
}

export function decodeChartXml(xml: string, sheetName: string): (ChartSource & Pick<SheetChart, "kind" | "title" | "legend">) | undefined {
  const chart = child(parseXml(xml), "chart");
  const plot = child(chart, "plotArea");
  const chartTypes: Record<string, ChartKind> = { lineChart: "line", areaChart: "area", pieChart: "pie", doughnutChart: "doughnut", scatterChart: "scatter", barChart: "column" };
  const types = plot?.children.filter((node) => node.name.endsWith("Chart"));
  if (types?.length !== 1 || !Object.hasOwn(chartTypes, types[0].name)) return undefined;
  const [main] = types;
  const grouping = child(main, "grouping")?.attrs.val;
  if (grouping && grouping !== "standard" && grouping !== "clustered") return undefined;
  const kind = main.name === "barChart" && child(main, "barDir")?.attrs.val === "bar" ? "bar" : chartTypes[main.name];
  const series = main.children.filter((node) => node.name === "ser");
  const values = series.map((entry) => readRef(child(entry, kind === "scatter" ? "yVal" : "val"), sheetName));
  if (!values.length || values.some((value) => !value)) return undefined;
  const valueRanges = values as CellRange[];
  const categories = readRef(child(series[0], kind === "scatter" ? "xVal" : "cat"), sheetName);
  const titleRefs = series.map((entry) => readRef(child(entry, "tx"), sheetName));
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
  return {
    ref: source.toString(), direction,
    kind, headers: titleRefs.every((entry) => entry !== undefined),
    categories: categories !== undefined, legend: !!child(chart, "legend"), title: xmlText(child(child(chart, "title"), "tx")).trim(),
  };
}

function readRef(container: XmlNode | undefined, sheetName: string): CellRange | undefined {
  const qualified = xmlText(child(child(container, "numRef") ?? child(container, "strRef"), "f")).trim();
  const bang = qualified.lastIndexOf("!");
  if (bang < 0) return undefined;
  const name = qualified.slice(0, bang).replace(/^'|'$/g, "").replaceAll("''", "'");
  return name.toLowerCase() === sheetName.toLowerCase() ? parseChartRange(qualified.slice(bang + 1)) : undefined;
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
