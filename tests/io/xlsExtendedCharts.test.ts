import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { InsertRowCommand } from "../../src/edit/InsertRowCommand";
import { FormulaEngine } from "../../src/formula/FormulaEngine";
import { packWorkbook, unpackWorkbook } from "../../src/io/workbookTransfer";
import { BiffStream } from "../../src/io/xls/biff";
import { parseXlsWorkbook } from "../../src/io/xls/readXlsWorkbook";
import { writeXlsWorkbook } from "../../src/io/xls/XlsWriter";
import { resolveChartData, type SheetChart } from "../../src/model/SheetChart";
import { Workbook } from "../../src/model/Workbook";

// This fixture was saved independently by LibreOffice, not by the writer under test.
function fixture() {
  const bytes = readFileSync("tests/fixtures/legacy-extended-charts.xls");
  return parseXlsWorkbook(new Uint8Array(bytes).buffer);
}

function roundTrip(book: Workbook) {
  const warnings: string[] = [];
  const result = parseXlsWorkbook(writeXlsWorkbook(book, items => warnings.push(...items)));
  expect(warnings).toEqual([]);
  expect(result.importWarnings).toEqual([]);
  return result;
}

describe("extended BIFF8 chart support", () => {
  it("reads independently produced plot styles, series groups and axis formats through the worker", async () => {
    const book = await unpackWorkbook(structuredClone(packWorkbook(fixture())), new AbortController().signal);
    expect(book.importWarnings).toEqual([]);
    const charts = book.active().charts;
    expect(charts.map(c => c.kind)).toEqual([
      "scatter", "scatter", "scatter", "bubble", "radar", "radar", "radar", "combo", "combo",
    ]);
    expect(charts.slice(0, 3).map(c => c.format?.scatterStyle)).toEqual([undefined, "line", "smoothMarker"]);
    expect(charts[0].format?.series?.[0].color).toBe("#000000");
    expect(charts.slice(4, 7).map(c => c.format?.radarStyle)).toEqual(["standard", undefined, "filled"]);
    expect(charts[7]).toMatchObject({ columnCount: 2, ref: "A1:D8" });
    expect(charts[7].secondary).toBeFalsy();
    expect(charts[8]).toMatchObject({
      columnCount: 2, secondary: true,
      format: { valueAxis: { title: "金额" }, secondaryAxis: { title: "毛利率", numberFormat: "0%" } },
    });
    expect(charts[8].bindings?.[2].categories).toBeUndefined();
    expect(roundTrip(book).active().charts).toEqual(charts);
  });

  it("retains live bubble-size links, including row insertions and undo", () => {
    const workbook = fixture(), sheet = workbook.active();
    const engine = new FormulaEngine();
    engine.attach(workbook, true);
    const chart = sheet.charts[3];
    expect(chart).toMatchObject({ kind: "bubble", ref: "A1:E8", categories: true, headers: true });
    sheet.rows.setCellText(1, 2, "79");
    engine.recalculate(sheet);
    expect(resolveChartData(sheet, chart).series.map(s => s.sizes?.[0])).toEqual([79, 9]);
    const insert = new InsertRowCommand({ workbook, sheet: () => sheet, engine: () => engine, afterChange() {} }, 4, 1);
    insert.do();
    const shifted = roundTrip(workbook).active();
    expect(shifted.charts[3].ref).toBe("A1:E9");
    expect(shifted.xlsCharts[3].references.map(link => link.ref)).toEqual([
      "B1", "B2:B9", "A2:A9", "C2:C9", "D1", "D2:D9", "A2:A9", "E2:E9",
    ]);
    insert.undo();
    sheet.charts[3] = { ...sheet.charts[3], title: "气泡大小" };
    const result = roundTrip(workbook).active();
    expect(result.charts[3]).toMatchObject({ ref: "A1:E8", title: "气泡大小" });
    expect(resolveChartData(result, result.charts[3]).series[0].sizes?.[0]).toBe(79);
  });

  it("changes series grouping and toggles the secondary axis without needing a title edit", () => {
    const book = fixture();
    const charts = book.active().charts;
    charts[7] = { ...charts[7], columnCount: 1 };
    const saved = roundTrip(book);
    expect(saved.active().charts[7].columnCount).toBe(1);
    saved.active().charts[7].secondary = true;
    const dual = roundTrip(saved);
    const sheet = dual.active();
    expect(sheet.charts[7]).toMatchObject({ secondary: true, columnCount: 1 });
    const records = [...new BiffStream(sheet.xlsCharts[7].data).records(0)];
    expect(records.filter(r => r.id === 0x1045).map(r => r.view.getUint16(0, true))).toEqual([0, 1, 1]);
    expect(records.filter(r => r.id === 0x1041)).toHaveLength(2);
    sheet.charts[7].secondary = false;
    expect(roundTrip(dual).active().charts[7].secondary).toBeFalsy();
  });

  it("writes newly inserted row-oriented bubbles, scatter variants, radar fills and dual-axis combos", () => {
    const book = Workbook.blank("Data");
    const sheet = book.active();
    const base = {
      direction: "rows" as const, title: "新建", ref: "A1:F3", headers: true, categories: true,
      legend: true, bounds: { x: 130, y: 60, width: 430, height: 290 },
    };
    const charts: SheetChart[] = [
      { ...base, id: 0, kind: "bubble", ref: "A1:F5" },
      { ...base, id: 1, kind: "scatter", format: { scatterStyle: "smooth", xAxis: { numberFormat: "0.00" } } },
      { ...base, id: 2, kind: "scatter", format: { scatterStyle: "lineMarker" } },
      { ...base, id: 3, kind: "radar", format: { radarStyle: "filled" } },
      { ...base, id: 4, kind: "combo", columnCount: 1, secondary: true, format: { secondaryAxis: { title: "完成率" } } },
    ];
    sheet.charts = charts;
    const saved = roundTrip(roundTrip(book)).active();
    expect(saved.charts).toHaveLength(charts.length);
    charts.forEach(({ bounds, ...chart }, index) => expect(saved.charts[index]).toMatchObject(chart));
    expect(saved.xlsCharts[0].references.map(r => r.ref)).toEqual([
      "A2", "B2:F2", "B1:F1", "B3:F3", "A4", "B4:F4", "B1:F1", "B5:F5",
    ]);
  });

  it("keeps unsupported mixed groupings intact instead of assigning fictitious axes", () => {
    const book = fixture(), raw = book.active().xlsCharts[7].data;
    const line = [...new BiffStream(raw).records(0)].find(r => r.id === 0x1018)!;
    new DataView(raw.buffer, raw.byteOffset).setUint16(line.offset, 0x101a, true);
    const saved = parseXlsWorkbook(writeXlsWorkbook(book));
    expect(saved.importWarnings.join()).toContain("XLS 嵌入图表");
    expect(saved.active().charts).toHaveLength(8);
    const result = parseXlsWorkbook(writeXlsWorkbook(saved));
    expect(result.active().xlsCharts).toHaveLength(9);
    expect(result.active().xlsCharts[7].preview).toBeUndefined();
  });
});
