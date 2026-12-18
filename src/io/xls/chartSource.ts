import { CellRange } from "../../model/CellRange";
import { parseChartRange, type ChartKind, type ChartSeriesBinding, type ChartSource } from "../../model/SheetChart";

// Derive links from the geometry, even when a series is temporarily empty.
// Rendering skips empty series, but their cell links must survive saving.
export function chartLinks(source: ChartSource & { kind?: ChartKind }): ChartSeriesBinding[] {
  if (source.bindings) return source.bindings;
  const range = parseChartRange(source.ref);
  if (!range) return [];
  const vertical = source.direction === "columns";
  const lanes = vertical ? range.colCount() : range.rowCount();
  const points = vertical ? range.rowCount() : range.colCount();
  const step = source.kind === "bubble" ? 2 : 1;
  const seriesCount = (lanes - Number(source.categories)) / step;
  if (points <= Number(source.headers) || !Number.isInteger(seriesCount) || seriesCount > 255) return [];
  const link = (lane: number, start: number, end: number) => {
    const { sri, sci } = range;
    const cells = vertical ? new CellRange(sri + start, sci + lane, sri + end, sci + lane)
      : new CellRange(sri + lane, sci + start, sri + lane, sci + end);
    return { ref: cells.toString() };
  };
  const values = (lane: number) => link(lane, Number(source.headers), points - 1);
  const bindings: ChartSeriesBinding[] = [];
  for (let lane = Number(source.categories); lane < lanes; lane += step) {
    bindings.push({
      title: source.headers ? link(lane, 0, 0) : undefined,
      values: values(lane),
      sizes: step === 2 ? values(lane + 1) : undefined,
      categories: source.categories ? values(0) : undefined,
    });
  }
  return bindings;
}

// Only expose a single editable range when it reproduces every original link.
export function chartSource(bindings: ChartSeriesBinding[], kind: ChartKind): ChartSource {
  const first = bindings[0];
  const headers = !!first.title, categories = !!first.categories;
  const values = CellRange.valueOf(first.values!.ref);
  const span = bindings.length * (kind === "bubble" ? 2 : 1) - 1;
  for (const vertical of [true, false]) {
    const sri = values.sri - Number(vertical ? headers : categories);
    const sci = values.sci - Number(vertical ? categories : headers);
    if (sri < 0 || sci < 0) continue;
    const area = new CellRange(sri, sci, values.eri + (vertical ? 0 : span),
      values.eci + (vertical ? span : 0));
    const source: ChartSource = { ref: area.toString(), direction: vertical ? "columns" : "rows", headers, categories };
    const links = chartLinks({ ...source, kind });
    if (links.length === bindings.length && bindings.every((series, i) => !series.name &&
      (["title", "values", "categories", "sizes"] as const).every(key =>
        !series[key]?.sheet && series[key]?.ref === links[i][key]?.ref))) return source;
  }
  return { ref: "", bindings, direction: "columns", headers, categories };
}
