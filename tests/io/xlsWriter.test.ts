import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { InsertRowCommand } from "../../src/edit/InsertRowCommand";
import { DeleteColumnCommand } from "../../src/edit/DeleteColumnCommand";
import { SetCellNoteCommand } from "../../src/edit/SetCellNoteCommand";
import { workbookStatistics } from "../../src/model/ReviewStatistics";
import { FormulaEngine } from "../../src/formula/FormulaEngine";
import { cellDisplay } from "../../src/model/Cell";
import { Workbook } from "../../src/model/Workbook";
import { CompoundFile, isCompoundFile } from "../../src/io/xls/CompoundFile";
import { parseXlsWorkbook } from "../../src/io/xls/readXlsWorkbook";
import { writeCompoundFile } from "../../src/io/xls/writeCompoundFile";
import { writeXlsWorkbook } from "../../src/io/xls/XlsWriter";
import { packWorkbook, unpackWorkbook } from "../../src/io/workbookTransfer";

function fixture(name: string) {
  return parseXlsWorkbook(new Uint8Array(readFileSync(`tests/fixtures/${name}.xls`)).buffer);
}

describe("native Excel 97–2003 save", () => {
  it("writes edited BIFF8 with cross-sheet formulas, styles, names, validation and links", async () => {
    const book = await unpackWorkbook(packWorkbook(fixture("legacy-workbook")), new AbortController().signal);
    const engine = new FormulaEngine();
    engine.attach(book, true);
    book.sheets[1].rows.setCellText(0, 0, "23");
    engine.recalculateAt([{ sheet: book.sheets[1], ri: 0, ci: 0 }]);
    const warnings: string[] = [];
    const bytes = writeXlsWorkbook(book, items => warnings.push(...items));
    expect(isCompoundFile(bytes)).toBe(true);
    expect(warnings).toEqual([]);
    const reloaded = parseXlsWorkbook(bytes);
    const sheet = reloaded.active();
    expect(reloaded.sheets.map(s => s.name)).toEqual(["销售数据", "选项"]);
    expect(sheet.getCell(1, 2)).toMatchObject({ text: "=选项!A1+B2", value: 503.25 });
    expect(sheet.getCell(1, 0)?.text).toBe("00123");
    expect(sheet.getCell(1, 3)).toMatchObject({
      hyperlink: "https://example.com/", note: "这是一条中文备注", noteAuthor: "Author",
    });
    expect(sheet.dataValidations[0].formula1).toBe('"完成,待办"');
    expect(sheet.getCellStyle(0, 0)).toMatchObject({ font: { bold: true, size: 16 }, color: "#ff0000", bgcolor: "#ccccff" });
    expect(cellDisplay(sheet.getCell(2, 0), sheet.getCellStyle(2, 0))).toBe("2026-12-03");
    expect(sheet.merges.getFirstIncludes(0, 1)?.toString()).toBe("A1:B1");
    expect(sheet.rows.getHeight(1)).toBe(36);
    expect(sheet.rows.isHidden(2)).toBe(true);
    expect(sheet.cols.isHidden(2)).toBe(true);
    expect(reloaded.definedNames).toEqual(book.definedNames);
    expect(reloaded.importWarnings).toEqual([]);
  });

  it("retains chart data, anchors, and notes through worker transfer and repeated saves", async () => {
    const input = fixture("legacy-charts");
    const book = await unpackWorkbook(structuredClone(packWorkbook(input)), new AbortController().signal);
    const sheet = book.active();
    const warnings: string[] = [];
    sheet.rows.setCellText(6, 2, "7821");
    sheet.rows.getCellOrNew(0, 0).note = "共存的注释";
    const engine = new FormulaEngine();
    engine.attach(book, true);
    engine.recalculate(sheet);
    book.addSheet("First");
    book.sheets.reverse();
    book.activeIndex = 1;
    sheet.name = "销售趋势";
    let saved = book;
    for (let i = 0; i < 2; i++) {
      saved = parseXlsWorkbook(writeXlsWorkbook(saved, items => warnings.push(...items)));
      const result = saved.active();
      expect(result.getCell(6, 2)?.value).toBe(7821);
      expect(result.getCell(0, 0)?.note).toBe("共存的注释");
      expect(result.xlsCharts).toHaveLength(3);
      expect(workbookStatistics(saved).book.charts).toBe(3);
      expect(result.xlsCharts.map(c => c.anchor)).toEqual(sheet.xlsCharts.map(c => c.anchor));
      expect(result.xlsCharts[0].references.map(r => r.ref)).toContain("C7:C18");
      expect(result.xlsCharts.every(c => c.references.every(r => r.index === 1))).toBe(true);
    }
    expect(warnings).toEqual([]);
  });

  it("updates chart ranges after structural edits and supports undo", () => {
    const workbook = fixture("legacy-charts");
    const sheet = workbook.active();
    const engine = new FormulaEngine();
    engine.attach(workbook, true);
    const host = { workbook, sheet: () => sheet, engine: () => engine, afterChange() {} };
    const refs = () => parseXlsWorkbook(writeXlsWorkbook(workbook)).active().xlsCharts[0].references.map(r => r.ref);
    const rows = new InsertRowCommand(host, 8, 2);
    rows.do();
    expect(refs()).toContain("C7:C20");
    const col = new DeleteColumnCommand(host, 0, 1);
    col.do();
    expect(refs()).toContain("B7:B20");
    col.undo();
    rows.undo();
    expect(refs()).toContain("C7:C18");
    const remove = new DeleteColumnCommand(host, 2, 1);
    remove.do();
    const warnings: string[] = [];
    writeXlsWorkbook(workbook, items => warnings.push(...items));
    expect(warnings.join()).toContain("图表无法保留");
    remove.undo();
    expect(refs()).toContain("C7:C18");
  });

  it("edits, deletes and restores native notes, including continued Unicode text", () => {
    const workbook = fixture("legacy-workbook");
    const sheet = workbook.active();
    const engine = new FormulaEngine();
    engine.attach(workbook, true);
    const host = { workbook, sheet: () => sheet, engine: () => engine, afterChange() {} };
    const read = () => parseXlsWorkbook(writeXlsWorkbook(workbook));
    const text = "汉".repeat(4110) + "😄" + "更多文字".repeat(1600);
    const edit = new SetCellNoteCommand(host, 1, 3, text);
    edit.do();
    workbook.sheets[1].rows.getCellOrNew(9, 5).note = "第二页";
    const result = read();
    expect(result.active().getCell(1, 3)).toMatchObject({ note: text, noteAuthor: "Author" });
    expect(result.sheets[1].getCell(9, 5)?.note).toBe("第二页");
    const remove = new SetCellNoteCommand(host, 1, 3, "");
    remove.do();
    expect(read().active().getCell(1, 3)?.note).toBeUndefined();
    remove.undo();
    expect(read().active().getCell(1, 3)?.note).toBe(text);
    edit.undo();
    expect(read().active().getCell(1, 3)?.note).toBe("这是一条中文备注");
  });

  it("preserves formula types, absolute references, frozen panes and protection", () => {
    const book = Workbook.blank("Input");
    const sheet = book.addSheet("计算");
    book.activeIndex = 1;
    book.sheets[0].visibility = "veryHidden";
    book.protection = { lockStructure: "1", workbookPassword: "CC12" };
    sheet.setFreeze(2, 1);
    sheet.protection = { sheet: "1", password: "CA44" };
    sheet.dataValidations = [{ attributes: { type: "custom", sqref: "B2:B9" }, formula1: "B2>$A$1" }];
    ["5", "4", "=SUM($A$1:A2)", '=IF(A3>5,"达标","未达标")', "=A3=9", "=1/0", "=ROUND(2.25,1)"]
      .forEach((text, ri) => sheet.rows.setCellText(ri, 0, text));
    const engine = new FormulaEngine();
    engine.attach(book);
    engine.recalculate(sheet);
    const result = parseXlsWorkbook(writeXlsWorkbook(book));
    const active = result.active();
    expect(result.activeIndex).toBe(1);
    expect(result.sheets[0].visibility).toBe("veryHidden");
    expect(result.protection).toEqual(book.protection);
    expect(active.protection).toEqual(sheet.protection);
    expect(active.freeze).toEqual([2, 1]);
    expect(active.dataValidations[0].formula1).toBe("B2>$A$1");
    expect(active.getCell(2, 0)).toMatchObject({ text: "=SUM($A$1:A2)", value: 9 });
    expect(active.getCell(3, 0)).toMatchObject({ value: "达标", formulaResult: "text" });
    expect(active.getCell(4, 0)).toMatchObject({ value: "TRUE", formulaResult: "boolean" });
    expect(active.getCell(5, 0)).toMatchObject({ value: "#DIV/0!", formulaResult: "error" });
    expect(active.getCell(6, 0)?.value).toBe(2.3);
  });

  it("continues Unicode strings, deduplicates and supports the last valid cell", () => {
    const book = Workbook.blank();
    const text = "中文😄".repeat(8191) + "XYZ";
    book.active().rows.setCellText(0, 0, text);
    book.active().rows.setCellText(65535, 255, text);
    const bytes = writeXlsWorkbook(book);
    expect(bytes.byteLength).toBeLessThan(120000);
    const result = parseXlsWorkbook(bytes).active();
    expect(result.getCell(0, 0)?.text).toBe(text);
    expect(result.getCell(65535, 255)?.text).toBe(text);
  });

  it("follows DIFAT sector chains beyond the header", () => {
    const bytes = new Uint8Array(16 * 1024 * 1024 + 7);
    bytes[bytes.length - 1] = 87;
    const contents = new CompoundFile(writeCompoundFile(bytes)).read("Workbook");
    expect(contents?.length).toBe(bytes.length);
    expect(contents?.at(-1)).toBe(87);
  });

  it("refuses oversized content and unsupported formulas rather than dropping them", () => {
    for (const [ri, ci] of [[65536, 0], [0, 256]]) {
      const book = Workbook.blank();
      book.active().rows.setCellText(ri, ci, "outside");
      expect(() => writeXlsWorkbook(book)).toThrow(/65,536/);
    }
    const book = Workbook.blank("Test");
    book.active().rows.setCellText(0, 0, "x".repeat(32768));
    expect(() => writeXlsWorkbook(book)).toThrow(/文本/);
    book.active().rows.setCellText(0, 0, "=UNIQUE(B1:B2)");
    expect(() => writeXlsWorkbook(book)).toThrow(/Test!A1/);
  });
});
