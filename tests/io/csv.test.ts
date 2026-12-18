import { describe, expect, it, vi } from "vitest";
import ExcelJS from "exceljs";
import { parseCsvWorkbook, readCsvWorkbook } from "../../src/io/csv/readCsvWorkbook";
import { writeCsvSheet } from "../../src/io/csv/writeCsvSheet";
import { FormulaEngine } from "../../src/formula/FormulaEngine";
import { XlsxWriter } from "../../src/io/xlsx/XlsxWriter";
import { cellDisplay } from "../../src/model/Cell";

const bytes = (text: string): ArrayBuffer => new TextEncoder().encode(text).buffer;

describe("CSV open", () => {
  it("reads BOM, commas, escaped quotes, and line breaks inside fields", () => {
    const book = parseCsvWorkbook(bytes('\uFEFF名称,备注,数量\r\n"张,三","第一行\r\n第二行 ""引号""",12.5\r\n,,\r\n李四,,3'), "名单.CSV");
    const sheet = book.active();
    expect(sheet.name).toBe("名单");
    expect(sheet.getCell(1, 0)?.text).toBe("张,三");
    expect(sheet.getCell(1, 1)?.text).toBe('第一行\r\n第二行 "引号"');
    expect(sheet.getCellStyle(1, 1).textwrap).toBe(true);
    expect(sheet.rows.getHeight(1)).toBeGreaterThan(sheet.rows.height);
    expect(sheet.getCell(1, 2)?.value).toBe(12.5);
    expect(sheet.rows.get(2)).toBeUndefined();
    expect(sheet.getCell(3, 0)?.text).toBe("李四");
  });

  it("opens Chinese GBK and BOM-marked UTF-16 CSV", () => {
    const gbk = Uint8Array.from([0xd0, 0xd5, 0xc3, 0xfb, 0x2c, 0xd5, 0xc5, 0xc8, 0xfd]).buffer;
    expect(parseCsvWorkbook(gbk).active().getCell(0, 1)?.text).toBe("张三");
    const utf16 = Uint8Array.from([0xff, 0xfe, 0xd3, 0x59, 44, 0, 0x20, 0x5f]).buffer;
    expect(parseCsvWorkbook(utf16).active().getCell(0, 1)?.text).toBe("张");
  });

  it("opens alternate separators while preserving empty fields and comma CSV", () => {
    const semicolon = parseCsvWorkbook(bytes('sep=;\r\n商品;"价格;每件";数量\r\n苹果;1,25;5')).active();
    expect(semicolon.getCell(0, 1)?.text).toBe("价格;每件");
    expect(semicolon.getCell(1, 1)?.text).toBe("1,25");
    expect(semicolon.getCell(1, 2)?.value).toBe(5);
    expect(parseCsvWorkbook(bytes("商品\t数量\n苹果\t2")).active().getCell(1, 1)?.value).toBe(2);
    const ragged = parseCsvWorkbook(bytes("商品,备注;单位\n苹果,,元;每件\n梨,"));
    expect(ragged.active().getCell(1, 1)).toBeUndefined();
    expect(ragged.active().getCell(1, 2)?.text).toBe("元;每件");
  });

  it("keeps IDs and formula-like fields as text after saving to XLSX", async () => {
    const book = parseCsvWorkbook(bytes('00123,123456789012345678,=2+2,42, 17 ,0x10'), "__so_editables.csv");
    const sheet = book.active();
    expect(sheet.name).toBe("Sheet1");
    expect(cellDisplay(sheet.getCell(0, 2), sheet.getCellStyle(0, 2))).toBe("=2+2");
    const excel = new ExcelJS.Workbook();
    await excel.xlsx.load(await new XlsxWriter().write(book));
    const row = excel.getWorksheet("Sheet1")!.getRow(1);
    expect(row.values).toEqual([, "00123", "123456789012345678", "=2+2", 42, " 17 ", "0x10"]);
  });

  it("accepts empty CSV and reports malformed quotes or out-of-bounds data", () => {
    expect(parseCsvWorkbook(bytes("")).active().usedRange()).toBeUndefined();
    expect(() => parseCsvWorkbook(bytes('正常,"未闭合'))).toThrow("第 1 行第 2 列");
    expect(() => parseCsvWorkbook(bytes(",".repeat(16384)))).toThrow("16,384 列");
  });
});

describe("CSV save", () => {
  it("round-trips edited UTF-8 text, field escapes, empty positions, and literal formulas", async () => {
    const sheet = parseCsvWorkbook(bytes('编号,备注\r\n00123,"张,三"\r\n\r\n,=2+2')).active();
    sheet.rows.setCellText(1, 1, '李,"四"\r\n第二行');

    const output = writeCsvSheet(sheet);
    const data = await output.arrayBuffer();
    expect(output.type).toBe("text/csv;charset=utf-8");
    expect([...new Uint8Array(data, 0, 3)]).toEqual([0xef, 0xbb, 0xbf]);
    expect(new TextDecoder().decode(data)).toBe('编号,备注\r\n00123,"李,""四""\r\n第二行"\r\n\r\n,=2+2\r\n');
    const reopened = parseCsvWorkbook(data).active();
    expect(reopened.getCell(1, 0)?.text).toBe("00123");
    expect(reopened.getCell(2, 0)).toBeUndefined();
    expect(reopened.getCell(3, 1)?.text).toBe("=2+2");
  });

  it("writes computed values and spreadsheet spills without exporting styles or charts", async () => {
    const book = parseCsvWorkbook(bytes("2,3"));
    const sheet = book.active();
    sheet.rows.setCellText(0, 2, "=SUM(A1:B1)");
    sheet.rows.setCellText(2, 1, "=SEQUENCE(2,2)");
    sheet.rows.setCell(200, 40, { style: 0 });
    const engine = new FormulaEngine();
    engine.attach(book);
    engine.recalculate(sheet);

    expect(new TextDecoder().decode(await writeCsvSheet(sheet).arrayBuffer()))
      .toBe("2,3,5\r\n\r\n,1,2\r\n,3,4\r\n");
  });

  it("protects single-column data from auto-detection of alternate separators", async () => {
    const sheet = parseCsvWorkbook(bytes("data")).active();
    sheet.rows.setCellText(0, 0, "A;B");
    sheet.rows.setCellText(1, 0, "C;D");
    const reopened = parseCsvWorkbook(await writeCsvSheet(sheet).arrayBuffer()).active();
    expect(reopened.getCell(0, 0)?.text).toBe("A;B");
    expect(reopened.getCell(1, 0)?.text).toBe("C;D");
    expect(reopened.getCell(0, 1)).toBeUndefined();
  });
});

it("yields CSV parsing between batches, honours cancellation and keeps quoted fields intact", async () => {
  const data = bytes('001,"a\nb",3\r\n'.repeat(3000));
  const stop = new AbortController();
  let clock = 0;
  const now = vi.spyOn(performance, "now").mockImplementation(() => clock += 10);
  try {
    const progress: number[] = [];
    await expect(readCsvWorkbook(data, stop.signal, fraction => {
      progress.push(fraction);
      stop.abort();
    })).rejects.toMatchObject({ name: "AbortError" });
    expect(progress).toHaveLength(1);
    expect(progress[0]).toBeGreaterThan(0);
    expect(progress[0]).toBeLessThan(1);
    const book = await readCsvWorkbook(data, new AbortController().signal, fraction => progress.push(fraction));
    expect(progress.length).toBeGreaterThan(2);
    expect(progress).toEqual([...progress].sort((a, b) => a - b));
    expect(book.active().getCell(2999, 0)?.text).toBe("001");
    expect(book.active().getCell(2999, 1)?.text).toBe("a\nb");
    expect(book.active().getCell(2999, 2)?.value).toBe(3);
  } finally {
    now.mockRestore();
  }
});
