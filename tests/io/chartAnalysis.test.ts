import { readFileSync } from "node:fs";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { InsertRowCommand } from "../../src/edit/InsertRowCommand";
import { packWorkbook, unpackWorkbook } from "../../src/io/workbookTransfer";
import { BiffStream } from "../../src/io/xls/biff";
import { parseXlsWorkbook } from "../../src/io/xls/readXlsWorkbook";
import { writeXlsWorkbook } from "../../src/io/xls/XlsWriter";
import { XlsxReader } from "../../src/io/xlsx/XlsxReader";
import { XlsxWriter } from "../../src/io/xlsx/XlsxWriter";
import { decodeChartXml } from "../../src/io/xlsx/chartXml";
import { resolveChartData } from "../../src/model/SheetChart";
import { Workbook } from "../../src/model/Workbook";
import { FormulaEngine } from "../../src/formula/FormulaEngine";

function fixture() {
  // Independent Excel 97–2003 fixture. Trendline and error records are
  // interleaved with the data series. The last chart uses a polynomial.
  return parseXlsWorkbook(new Uint8Array(readFileSync("tests/fixtures/legacy-analysis.xls")).buffer);
}

function sample() {
  const book = Workbook.blank("Sales");
  const sheet = book.active();
  [["Month", "A", "B"], ["1", "", "125"], ["2", "", "149"], ["3", "", "183"]]
    .forEach((row, ri) => row.forEach((text, ci) => sheet.rows.setCellText(ri, ci, text)));
  new FormulaEngine().recalculate(sheet);
  sheet.charts = [{
    id: 0, ref: "A1:C4", direction: "columns", headers: true, categories: true,
    bounds: { x: 40, y: 40, width: 480, height: 300 }, kind: "line", title: "Sales", legend: true,
    format: { series: [{}, { linearTrend: true, showEquation: true, showRSquared: true, errorPercent: 6.25 }] },
  }];
  return book;
}

describe("trendline and error bar records", () => {
  it("maps BIFF auxiliary series to their parents including polynomial trendlines", async () => {
    const book = await unpackWorkbook(structuredClone(packWorkbook(fixture())), new AbortController().signal);
    const sheet = book.active();
    expect(sheet.xlsCharts).toHaveLength(5);
    expect(sheet.charts.map(c => c.kind)).toEqual(["line", "column", "scatter", "area", "line"]);
    const [line, , scatter] = sheet.charts;
    expect(line.ref).toBe("A1:C9");
    expect(line.format?.series).toMatchObject([{ linearTrend: true, showEquation: true, showRSquared: true }, { errorPercent: 7.5 }]);
    expect(scatter.format?.series).toMatchObject([{ linearTrend: true }, { linearTrend: true, errorPercent: 7.5 }]);
    expect(sheet.charts[4].format?.series?.[0]).toMatchObject({ polynomialOrder: 2 });
    const before = line.format!.series!;
    line.format = { series: [{ ...before[0], linearTrend: false, errorPercent: 12 }, { labels: { showValues: true } }] };
    const result = parseXlsWorkbook(writeXlsWorkbook(book)).active();
    const updated = result.charts[0].format!.series!;
    expect(updated[0].linearTrend).toBeUndefined();
    expect(updated[0].errorPercent).toBe(12);
    expect(updated[1].errorPercent).toBeUndefined();
    expect(updated[1].labels?.showValues).toBe(true);
    expect(result.xlsCharts).toHaveLength(5);
    const polynomial = [...new BiffStream(result.xlsCharts[4].data).records(0)].find(r => r.id === 0x104b);
    expect(polynomial?.bytes[1]).toBe(2);
  });

  it("keeps auxiliary counts in sync with their data ranges after inserting rows", () => {
    const workbook = fixture(), sheet = workbook.active();
    const engine = new FormulaEngine();
    engine.attach(workbook, true);
    const insert = new InsertRowCommand({ workbook, sheet: () => sheet, engine: () => engine, afterChange() {} }, 4, 2);
    insert.do();
    const saved = parseXlsWorkbook(writeXlsWorkbook(workbook)).active();
    expect(saved.charts[0].ref).toBe("A1:C11");
    const series = [...new BiffStream(saved.xlsCharts[0].data).records(0)].filter(r => r.id === 0x1003);
    expect(series.map(r => r.view.getUint16(6, true))).toEqual([10, 10, 10, 10, 10]);
  });

  it("retains asymmetric BIFF errors without inventing a matching error", () => {
    const book = fixture();
    const raw = book.active().xlsCharts[1].data;
    const negative = [...new BiffStream(raw).records(0)].find(r => r.id === 0x105b && r.bytes[0] === 4)!;
    negative.view.setFloat64(4, 16, true);
    const saved = parseXlsWorkbook(writeXlsWorkbook(book));
    expect(saved.active().xlsCharts[1].preview).toBeUndefined();
    expect(saved.active().xlsCharts).toHaveLength(5);
  });

  it.each(["xls", "xlsx"])("keeps series positions and analysis after two %s saves", async format => {
    let book = sample();
    expect(resolveChartData(book.active(), book.active().charts[0]).series[1].name).toBe("B");
    for (let i = 0; i < 2; i++) {
      book = format === "xls" ? parseXlsWorkbook(writeXlsWorkbook(book))
        : await new XlsxReader().read(await new XlsxWriter().write(book));
      const chart = book.active().charts[0];
      expect(chart.format?.series?.[0].linearTrend).toBeUndefined();
      expect(chart.format?.series?.[1]).toMatchObject({
        linearTrend: true, showEquation: true, showRSquared: true, errorPercent: 6.25,
      });
      expect(book.importWarnings).toEqual([]);
    }
  });

  it.each(["xls", "xlsx"])("edits a native polynomial, then removes it without losing errors in %s", async format => {
    const book = fixture();
    const roundTrip = async (book: Workbook) => format === "xls" ? parseXlsWorkbook(writeXlsWorkbook(book))
      : new XlsxReader().read(await new XlsxWriter().write(book));
    const styles = book.active().charts[4].format!.series!;
    styles[0] = { polynomialOrder: 6, showEquation: true, showRSquared: true, errorPercent: 5 };
    styles[1] = { ...styles[1], linearTrend: true };
    const saved = await roundTrip(book);
    const updated = saved.active().charts[4].format!.series!;
    expect(updated[0]).toMatchObject(styles[0]);
    expect(updated[0].linearTrend).toBeUndefined();
    expect(updated[1]).toMatchObject({ linearTrend: true, errorPercent: 7.5 });
    updated[0] = { errorPercent: 5 };
    const reopened = await roundTrip(saved);
    const removed = reopened.active().charts[4].format!.series![0];
    expect(removed.polynomialOrder).toBeUndefined();
    expect(removed.showEquation).toBeUndefined();
    expect(removed.errorPercent).toBe(5);
  });

  it("preserves unsupported polynomial orders in the original native chart", async () => {
    const book = fixture();
    const record = [...new BiffStream(book.active().xlsCharts[4].data).records(0)].find(r => r.id === 0x104b)!;
    record.view.setUint8(1, 7);
    const saved = parseXlsWorkbook(writeXlsWorkbook(book));
    expect(saved.active().xlsCharts[4].preview).toBeUndefined();
    const zip = await JSZip.loadAsync(await new XlsxWriter().write(sample()));
    const part = "xl/charts/humpChart1.xml";
    const xml = await zip.file(part)!.async("string");
    zip.file(part, xml.replace('trendlineType val="linear"/>', 'trendlineType val="poly"/><c:order val="7"/>'));
    const loaded = await new XlsxReader().read(await zip.generateAsync({ type: "arraybuffer" }));
    expect(loaded.active().charts).toHaveLength(0);
    expect(loaded.active().preservedCharts[0].xml).toContain('<c:order val="7"/>');
  });

  it("uses native XLSX settings and preserves externally changed models even with old app metadata", async () => {
    const zip = await JSZip.loadAsync(await new XlsxWriter().write(sample()));
    const part = "xl/charts/humpChart1.xml";
    const xml = await zip.file(part)!.async("string");
    expect(decodeChartXml(xml, "Sales")?.format?.series?.[1]).toMatchObject({
      linearTrend: true, showEquation: true, showRSquared: true, errorPercent: 6.25,
    });
    zip.file(part, xml.replace('trendlineType val="linear"', 'trendlineType val="exp"'));
    const loaded = await new XlsxReader().read(await zip.generateAsync({ type: "arraybuffer" }));
    expect(loaded.active().charts).toHaveLength(0);
    expect(loaded.active().preservedCharts[0].xml).toContain('trendlineType val="exp"');
    const saved = await new XlsxReader().read(await new XlsxWriter().write(loaded));
    expect(saved.active().preservedCharts[0].xml).toContain('trendlineType val="exp"');
  });
});
