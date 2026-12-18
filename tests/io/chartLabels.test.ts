import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { packWorkbook, unpackWorkbook } from "../../src/io/workbookTransfer";
import { parseXlsWorkbook } from "../../src/io/xls/readXlsWorkbook";
import { writeXlsWorkbook } from "../../src/io/xls/XlsWriter";
import { XlsxReader } from "../../src/io/xlsx/XlsxReader";
import { XlsxWriter } from "../../src/io/xlsx/XlsxWriter";
import { seriesLabels, type SheetChart } from "../../src/model/SheetChart";
import { Workbook } from "../../src/model/Workbook";

function labels(chart: SheetChart, index = 0) {
  return seriesLabels(chart.format, index, chart.kind);
}

describe("chart data labels", () => {
  it("reads independently generated XLS labels, including extended fields and mixed series", async () => {
    const input = readFileSync("tests/fixtures/legacy-labels.xls");
    const original = parseXlsWorkbook(new Uint8Array(input).buffer);
    const book = await unpackWorkbook(structuredClone(packWorkbook(original)), new AbortController().signal);
    const charts = book.active().charts;
    expect(charts).toHaveLength(8);
    expect(labels(charts[0])).toEqual({ showValues: true });
    expect(labels(charts[1])).toEqual({});
    expect(labels(charts[1], 1)).toEqual({ showCategory: true, showValues: true });
    expect(labels(charts[2])).toEqual({ showPercent: true });
    expect(labels(charts[3])).toEqual({ showCategory: true, showValues: true, showPercent: true });
    expect(labels(charts[4])).toEqual({ showCategory: true });
    expect(labels(charts[5])).toEqual({ showValues: true });
    expect(labels(charts[6])).toEqual({});
    charts[0].format = { ...charts[0].format, showValues: false };
    charts[1].title = "新标题";
    const saved = parseXlsWorkbook(writeXlsWorkbook(book));
    expect(saved.importWarnings).toEqual([]);
    const next = saved.active().charts;
    expect(labels(next[0])).toEqual({});
    expect(labels(next[1])).toEqual({});
    expect(labels(next[1], 1)).toEqual(labels(charts[1], 1));
    expect(next[1].title).toBe("新标题");
    expect(labels(next[3])).toEqual(labels(charts[3]));
  });

  it.each(["xls", "xlsx"])("keeps selected label fields and series overrides on repeated %s saves", async format => {
    const book = Workbook.blank("Data");
    const sheet = book.active();
    [["季度", "收入", "利润"], ["1", "800", "240"], ["2", "950", "340"]].forEach((row, ri) => {
      row.forEach((text, ci) => sheet.rows.setCellText(ri, ci, text));
    });
    const base = {
      direction: "columns" as const, title: "销售", ref: "A1:C3", headers: true, categories: true,
      legend: true, bounds: { x: 30, y: 30, width: 470, height: 280 },
    };
    sheet.charts = [
      { ...base, id: 0, kind: "combo", columnCount: 1, secondary: true,
        format: { showValues: true, series: [{ labels: {} }, { labels: { showSeriesName: true, showValues: true } }] } },
      { ...base, id: 1, kind: "pie", ref: "A1:B3", format: { showCategory: true, showPercent: true, showValues: true } },
      { ...base, id: 2, kind: "bubble", format: { showBubbleSize: true, showSeriesName: true } },
      { ...base, id: 3, kind: "radar", format: { showValues: true } },
      { ...base, id: 4, kind: "doughnut", format: { series: [{ labels: { showPercent: true } }, {}] } },
    ];
    let saved = book;
    for (let i = 0; i < 2; i++) {
      saved = format === "xls" ? parseXlsWorkbook(writeXlsWorkbook(saved))
        : await new XlsxReader().read(await new XlsxWriter().write(saved));
      const charts = saved.active().charts;
      expect(charts).toHaveLength(5);
      expect(labels(charts[0])).toEqual({});
      expect(labels(charts[0], 1)).toEqual({ showSeriesName: true, showValues: true });
      expect(labels(charts[1])).toEqual({ showCategory: true, showPercent: true, showValues: true });
      expect(labels(charts[2])).toEqual({ showBubbleSize: true, showSeriesName: true });
      expect(labels(charts[3])).toEqual({ showValues: true });
      expect(labels(charts[4])).toEqual({ showPercent: true });
      expect(labels(charts[4], 1)).toEqual({});
    }
  });
});
