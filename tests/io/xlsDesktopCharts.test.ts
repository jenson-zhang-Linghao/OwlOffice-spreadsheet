import { readFileSync } from "node:fs";
import { expect, it } from "vitest";
import { BiffStream, BOF } from "../../src/io/xls/biff";
import { BiffWriter } from "../../src/io/xls/BiffWriter";
import { CompoundFile } from "../../src/io/xls/CompoundFile";
import { parseXlsWorkbook } from "../../src/io/xls/readXlsWorkbook";
import { writeCompoundFile } from "../../src/io/xls/writeCompoundFile";
import { writeXlsWorkbook } from "../../src/io/xls/XlsWriter";
import { resolveChartData } from "../../src/model/SheetChart";

// Recreate the extra records emitted by Excel for Mac 16.115.2 without
// checking in a desktop workbook containing local document metadata.
function desktopChart(objectType?: number) {
  const src = new Uint8Array(readFileSync("tests/fixtures/legacy-charts.xls"));
  const data = new CompoundFile(src.buffer).read("Workbook")!;
  const stream = new BiffStream(data);
  const chart = [...stream.records(0)].find(r => r.id === BOF && r.view.getUint16(2, true) === 0x20)!;
  const records = [...stream.records(chart.end)];
  const units = records.find(r => r.id === 0x1001)!;
  const title = records.find(r => r.id === 0x1051 && r.bytes[0] === 0 && r.bytes[1] === 2)!;
  const font = records.find(r => r.id === 0x1026 && r.offset > title.offset)!;
  const out = new BiffWriter();
  out.bytes(data.subarray(0, units.offset));
  out.record(0xec, w => w.bytes(Buffer.from(
    "0f0002f048000000700008f00800000001000000001c00000f0003f0300000000f0004f028000000" +
    "010009f0100000000000000000000000000000000000000002000af008000000001c000005000000", "hex")));
  if (objectType) {
    out.record(0x5d, w => w.word(0x15).word(18).word(objectType).word(1).word(0x6010).bytes(new Uint8Array(16)));
    out.record(0x1b6, w => w.bytes(new Uint8Array(18)));
  }
  out.bytes(data.subarray(units.offset, title.end));
  out.record(0x100d, w => w.word(0).string("旧系列名称", true));
  out.bytes(data.subarray(title.end, font.end));
  out.record(0x1050, w => w.word(2).word(0).word(13).word(4).word(0));
  out.bytes(data.subarray(font.end));
  return parseXlsWorkbook(writeCompoundFile(out.data()));
}

it("removes only the chart drawing, retains live series links and remaps rich text fonts", () => {
  const book = desktopChart();
  expect(book.importWarnings).toEqual([]);
  const sheet = book.active();
  expect(sheet.charts[0].ref).toBe("B6:E18");
  sheet.rows.setCellText(5, 2, "新系列");
  const saved = parseXlsWorkbook(writeXlsWorkbook(book)).active();
  expect(saved.charts).toHaveLength(3);
  expect(resolveChartData(saved, saved.charts[0]).series[0].name).toBe("新系列");
  const chart = saved.xlsCharts[0];
  const records = [...new BiffStream(chart.data).records(0)];
  expect(records.some(r => r.id === 0xec)).toBe(false);
  const runs = records.find(r => r.id === 0x1050)!;
  expect(runs.view.getUint16(4, true)).not.toBe(13);
  expect(runs.view.getUint16(8, true)).toBe(0);
  expect(chart.fonts.find(f => f.offset === runs.offset + 8)?.style.font).toBeDefined();
});

it("warns about omitted chart text boxes and never copies nested controls", () => {
  const withText = desktopChart(6);
  expect(withText.active().charts).toHaveLength(3);
  expect(withText.importWarnings.join()).toContain("绘图对象");
  const control = desktopChart(7);
  expect(control.active().charts).toHaveLength(2);
  expect(control.importWarnings.join()).toContain("图表");
});
