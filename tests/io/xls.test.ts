import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { FormulaEngine } from "../../src/formula/FormulaEngine";
import { validationOptions } from "../../src/formula/validationOptions";
import { BiffStream } from "../../src/io/xls/biff";
import { decodeBiffFormula } from "../../src/io/xls/biffFormula";
import { readSharedStrings } from "../../src/io/xls/biffStrings";
import { parseXlsWorkbook } from "../../src/io/xls/readXlsWorkbook";
import { packWorkbook, unpackWorkbook } from "../../src/io/workbookTransfer";
import { XlsxReader } from "../../src/io/xlsx/XlsxReader";
import { XlsxWriter } from "../../src/io/xlsx/XlsxWriter";
import { cellDisplay } from "../../src/model/Cell";

function sample(name = "legacy-workbook"): Uint8Array<ArrayBuffer> {
  return new Uint8Array(readFileSync(`tests/fixtures/${name}.xls`));
}

describe("native Excel 97–2003 open", () => {
  it("reads a BIFF8 workbook, recalculates a cross-sheet formula, and saves as XLSX", async () => {
    const parsed = parseXlsWorkbook(sample().buffer);
    const book = await unpackWorkbook(packWorkbook(parsed), new AbortController().signal);
    const [sheet, lists] = book.sheets;
    expect(book.sheets.map((item) => item.name)).toEqual(["销售数据", "选项"]);
    expect(sheet.getCell(0, 0)?.text).toBe("中文销售报表");
    expect(sheet.merges.getFirstIncludes(0, 1)?.toString()).toBe("A1:B1");
    expect(sheet.getCellStyle(0, 0)).toMatchObject({ font: { bold: true, size: 16 }, color: "#ff0000", bgcolor: "#ccccff" });
    expect(sheet.getCell(1, 0)?.text).toBe("00123");
    expect(sheet.getCell(1, 1)?.value).toBe(480.25);
    expect(cellDisplay(sheet.getCell(2, 0), sheet.getCellStyle(2, 0))).toBe("2026-12-03");
    expect(sheet.rows.getHeight(1)).toBe(36);
    expect(sheet.rows.isHidden(2)).toBe(true);
    expect(sheet.cols.isHidden(2)).toBe(true);
    expect(sheet.getCell(1, 3)?.hyperlink).toBe("https://example.com/");
    expect(sheet.getCellControlKind(1, 4)).toBe("dropdown");
    expect(validationOptions(book, sheet, sheet.dataValidations[0].formula1)).toEqual(["完成", "待办"]);
    expect(book.definedNames).toContainEqual(expect.objectContaining({ name: "SalesTotal", formula: "销售数据!$B$2" }));
    expect(book.importWarnings).toEqual([]);
    expect(sheet.getCell(1, 3)).toMatchObject({ note: "这是一条中文备注", noteAuthor: "Author" });
    expect(sheet.getCell(1, 2)).toMatchObject({ text: "=选项!A1+B2", value: 500.25 });

    const engine = new FormulaEngine();
    engine.attach(book, true);
    lists.rows.setCellText(0, 0, "23");
    engine.recalculateAt([{ sheet: lists, ri: 0, ci: 0 }]);
    expect(sheet.getCell(1, 2)?.value).toBe(503.25);

    const reopened = await new XlsxReader().read(await new XlsxWriter().write(book));
    expect(reopened.active().getCell(1, 2)).toMatchObject({ text: "=选项!A1+B2", value: 503.25 });
    expect(reopened.active().getCell(1, 0)?.text).toBe("00123");
    expect(reopened.active().getCell(1, 3)?.hyperlink).toBe("https://example.com/");
    expect(reopened.active().dataValidations[0].formula1).toBe('"完成,待办"');
    expect(reopened.definedNames.map(({ name }) => name)).toEqual(["SalesTotal"]);
  });

  it("opens a regular-sector workbook and reports its chart objects", () => {
    const book = parseXlsWorkbook(sample("legacy-charts").buffer);
    expect(book.sheets.map((sheet) => sheet.name)).toEqual(["渠道运营"]);
    expect(book.active().getCell(1, 1)?.text).toBe("渠道订单与准时履约");
    expect(book.active().xlsCharts).toHaveLength(3);
    expect(book.active().charts.map(c => [c.kind, c.ref])).toEqual([
      ["column", "B6:E18"], ["line", "B23:E35"], ["doughnut", "B40:C43"],
    ]);
    expect(book.importWarnings).toEqual([]);
  });

  it("retains cached values and reports undecodable formulas", () => {
    const bytes = sample();
    const original = Uint8Array.from([0x5a, 1, 0, 0, 0, 0, 0xc0, 0x44, 1, 0, 1, 0xc0, 3]);
    const at = bytes.findIndex((_, i) => original.every((value, offset) => bytes[i + offset] === value));
    expect(at).toBeGreaterThan(0);
    bytes[at] = 0xff;
    const book = parseXlsWorkbook(bytes.buffer);
    expect(book.active().getCell(1, 2)).toMatchObject({ text: "500.25", value: 500.25 });
    expect(book.importWarnings.some((warning) => warning.includes("部分公式"))).toBe(true);
  });

  it("rejects other containers and truncated files", () => {
    expect(() => parseXlsWorkbook(new TextEncoder().encode("姓名,数据").buffer)).toThrow(/不是 Excel 97–2003/);
    expect(() => parseXlsWorkbook(sample().slice(0, 520).buffer)).toThrow(/OLE/);
  });

  it("joins shared strings across Continue records and respects their changed encoding", () => {
    const sst = [0xfc, 0x00, 13, 0, 2, 0, 0, 0, 2, 0, 0, 0, 3, 0, 1, 0x2d, 0x4e];
    const continuation = [0x3c, 0, 7, 0, 0, 0x41, 0xe9, 1, 0, 0, 0x5a];
    const stream = new BiffStream(Uint8Array.from([...sst, ...continuation]));
    expect(readSharedStrings(stream.continued(stream.record(0)))).toEqual(["中Aé", "Z"]);
  });

  it("reconstructs ranges and shared formula offsets", () => {
    const context = { referenceSheets: ["选项"], names: ["SalesTotal"] };
    expect(decodeBiffFormula(Uint8Array.from([0x25, 0, 0, 2, 0, 0, 0, 0, 0, 0x19, 0x10, 0, 0]),
      { ri: 0, ci: 0 }, context)).toBe("SUM($A$1:$A$3)");
    expect(decodeBiffFormula(Uint8Array.from([0x2c, 0xff, 0xff, 0xff, 0xc0]),
      { ri: 3, ci: 2 }, context)).toBe("B3");
  });
});
