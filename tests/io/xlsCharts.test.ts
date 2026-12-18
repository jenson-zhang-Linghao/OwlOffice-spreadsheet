import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { ChangeChartCommand } from "../../src/edit/ChangeChartCommand";
import { FormulaEngine } from "../../src/formula/FormulaEngine";
import { packWorkbook, unpackWorkbook } from "../../src/io/workbookTransfer";
import { BiffStream } from "../../src/io/xls/biff";
import { parseXlsWorkbook } from "../../src/io/xls/readXlsWorkbook";
import { writeXlsWorkbook } from "../../src/io/xls/XlsWriter";
import { workbookStatistics } from "../../src/model/ReviewStatistics";
import { resolveChartData, type SheetChart } from "../../src/model/SheetChart";
import { Workbook } from "../../src/model/Workbook";

function fixture() {
  return parseXlsWorkbook(new Uint8Array(readFileSync("tests/fixtures/legacy-charts.xls")).buffer);
}

function roundTrip(book: Workbook) {
  const warnings: string[] = [];
  const result = parseXlsWorkbook(writeXlsWorkbook(book, items => warnings.push(...items)));
  expect(warnings).toEqual([]);
  return result;
}

describe("editable XLS charts", () => {
  it("renders live worksheet values after worker transfer and keeps edited geometry and axes", async () => {
    const book = await unpackWorkbook(structuredClone(packWorkbook(fixture())), new AbortController().signal);
    const sheet = book.active();
    const engine = new FormulaEngine();
    engine.attach(book, true);
    const [original, line] = sheet.charts;
    expect(original.title).toBe("三渠道月度订单（单）");
    expect(original.format?.series?.map(item => item.color)).toEqual(["#233b50", "#336b87", "#a05c43"]);
    expect(line.format?.valueAxis?.numberFormat).toContain("%");
    expect(resolveChartData(sheet, original).series).toHaveLength(3);
    sheet.rows.setCellText(6, 2, "8923");
    engine.recalculate(sheet);
    expect(resolveChartData(sheet, original).series[0].values[0]).toBe(8923);
    const bounds = { x: 437, y: 56, width: 502, height: 312 };
    const edit = new ChangeChartCommand(sheet, original.id, {
      ...original, bounds, ref: "B6:D14", title: "修改后的订单", legend: false, kind: "bar", grouping: "stacked",
      format: { ...original.format, xAxis: { title: "月份" }, valueAxis: { title: "订单数" } },
    }, () => {});
    edit.do();
    const saved = roundTrip(roundTrip(book)).active();
    expect(saved.charts).toHaveLength(3);
    expect(saved.charts[0]).toMatchObject({
      ref: "B6:D14", title: "修改后的订单", legend: false, kind: "bar", grouping: "stacked",
      format: { xAxis: { title: "月份" }, valueAxis: { title: "订单数" } },
    });
    for (const key of Object.keys(bounds) as Array<keyof typeof bounds>) {
      expect(saved.charts[0].bounds[key]).toBeCloseTo(bounds[key], 0);
    }
    expect(saved.xlsCharts[1].anchor).toEqual(sheet.xlsCharts[1].anchor);
    expect(resolveChartData(saved, saved.charts[0]).series[0].values).toHaveLength(8);
    edit.undo();
    expect(roundTrip(book).active().charts[0].title).toBe(original.title);
  });

  it("resizes the original chart without rebuilding its plot records", () => {
    const book = fixture(), sheet = book.active();
    const bounds = { x: 132, y: 86, width: 479, height: 275 };
    sheet.charts[0] = { ...sheet.charts[0], bounds };
    const saved = roundTrip(book).active();
    const data = saved.xlsCharts[0].data;
    const record = [...new BiffStream(data).records(0)].find(r => r.id === 0x1002)!;
    expect(record.view.getUint32(8, true)).toBe(bounds.width * 0.75 * 65536);
    expect(record.view.getUint32(12, true)).toBe(bounds.height * 0.75 * 65536);
    expect(data.length).toBe(sheet.xlsCharts[0].data.length);
    expect(saved.charts[0].bounds.x).toBeCloseTo(bounds.x, 0);
    expect(saved.charts[0].bounds.height).toBeCloseTo(bounds.height, 0);
  });

  it("does not restore deleted charts when a new one reuses an ID", () => {
    const book = fixture(), sheet = book.active();
    const old = sheet.charts[2];
    const remove = new ChangeChartCommand(sheet, old.id, undefined, () => {});
    remove.do();
    expect(workbookStatistics(book).book.charts).toBe(2);
    expect(roundTrip(book).active().xlsCharts).toHaveLength(2);
    const insert = new ChangeChartCommand(sheet, old.id, {
      ...old, xlsIndex: undefined, kind: "pie", title: "新饼图",
    }, () => {});
    insert.do();
    expect(roundTrip(book).active().charts.map(chart => chart.kind)).toEqual(["column", "line", "pie"]);
    insert.undo();
    remove.undo();
    expect(roundTrip(book).active().charts[2].kind).toBe("doughnut");
  });

  it("writes all six basic chart types and keeps row-oriented series including empty cells", () => {
    const book = Workbook.blank("Data");
    const sheet = book.active();
    const kinds = ["column", "bar", "line", "area", "pie", "doughnut"] as const;
    sheet.rows.setCellText(1, 1, "10");
    sheet.charts = kinds.map((kind, id) => ({
      id, kind, ref: kind === "pie" ? "A1:D2" : "A1:D3", direction: "rows", headers: true, categories: true,
      title: kind, legend: true, bounds: { x: 120, y: 50 + 310 * id, width: 400, height: 300 },
    }));
    const saved = roundTrip(book);
    expect(saved.importWarnings).toEqual([]);
    expect(saved.active().charts.map(chart => chart.kind)).toEqual(kinds);
    expect(saved.active().charts[0]).toMatchObject({ direction: "rows", ref: "A1:D3", legend: true });
    expect(saved.active().xlsCharts[0].references.map(link => link.ref))
      .toEqual(["A2", "B2:D2", "B1:D1", "A3", "B3:D3", "B1:D1"]);
  });

  it("resolves forward references and keeps cross-sheet links on rename", () => {
    const book = Workbook.blank("Charts");
    const data = book.addSheet("Source");
    data.rows.setCellText(1, 1, "42");
    book.activeIndex = 0;
    const chart: SheetChart = {
      id: 0, kind: "area", ref: "", direction: "columns", title: "数据", headers: false, categories: false,
      legend: true, bindings: [{ values: { sheet: "Source", ref: "B2:B4" } }],
      bounds: { x: 20, y: 40, width: 360, height: 240 },
    };
    book.active().charts = [chart];
    const saved = roundTrip(book);
    saved.renameSheet(1, "源数据");
    const next = roundTrip(saved);
    const result = next.active().charts[0];
    expect(result.bindings?.[0].values).toEqual({ sheet: "源数据", ref: "B2:B4" });
    expect(resolveChartData(next.active(), result, name => next.sheets.find(s => s.name === name)).series[0].values[0]).toBe(42);
  });

  it("keeps unsupported drawing records opaque without duplicating or hiding supported charts", () => {
    const book = fixture(), sheet = book.active();
    const data = sheet.xlsCharts[0].data;
    const bar = [...new BiffStream(data).records(0)].find(r => r.id === 0x1017)!;
    new DataView(data.buffer, data.byteOffset).setUint16(bar.offset, 0x103f, true); // Unsupported surface chart
    const saved = roundTrip(roundTrip(book));
    expect(saved.importWarnings.join()).toContain("XLS 嵌入图表");
    expect(saved.active().charts.map(chart => chart.kind)).toEqual(["line", "doughnut"]);
    expect(saved.active().xlsCharts).toHaveLength(3);
    expect(workbookStatistics(saved).book.charts).toBe(3);
  });
});
