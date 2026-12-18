import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { DeleteColumnCommand } from "../../src/edit/DeleteColumnCommand";
import { InsertRowCommand } from "../../src/edit/InsertRowCommand";
import { FormulaEngine } from "../../src/formula/FormulaEngine";
import { packWorkbook, unpackWorkbook } from "../../src/io/workbookTransfer";
import { BiffStream, EOF } from "../../src/io/xls/biff";
import { CompoundFile } from "../../src/io/xls/CompoundFile";
import { parseXlsWorkbook } from "../../src/io/xls/readXlsWorkbook";
import { writeCompoundFile } from "../../src/io/xls/writeCompoundFile";
import { writeXlsWorkbook } from "../../src/io/xls/XlsWriter";
import { Workbook } from "../../src/model/Workbook";
import { paginateSheet } from "../../src/print/PrintPaginator";
import { PrintSetup } from "../../src/print/PrintSetup";

// Independent Excel 97–2003 fixture from LibreOffice. Includes both native
// names and _xlnm aliases, plus a user-defined name after the print names.
const fixture = () => new Uint8Array(readFileSync("tests/fixtures/legacy-print.xls")).buffer;
const first = {
  printAreas: ["A1:H15", "A18:H31"], repeatRows: [0, 1], repeatColumns: [0, 1],
  rowBreaks: [8, 23], columnBreaks: [5],
};
const second = {
  printAreas: ["B2:G16"], repeatRows: [1, 2], repeatColumns: undefined,
  rowBreaks: [8, 23], columnBreaks: [5],
};

function save(book: Workbook) {
  const warnings: string[] = [];
  const bytes = writeXlsWorkbook(book, items => warnings.push(...items));
  expect(warnings).toEqual([]);
  const result = parseXlsWorkbook(bytes);
  expect(result.importWarnings).toEqual([]);
  return result;
}

describe("native XLS print layout", () => {
  it("binds built-ins to the correct sheet without shifting name indices, including worker transfer", async () => {
    const book = await unpackWorkbook(structuredClone(packWorkbook(parseXlsWorkbook(fixture()))), new AbortController().signal);
    expect(book.importWarnings).toEqual([]);
    expect(book.definedNames.map(n => n.name)).toEqual(["Revenue"]);
    expect(book.active().getCell(0, 8)).toMatchObject({ text: "=Revenue+1", value: 102 });
    expect(book.sheets[0].pageLayout).toMatchObject(first);
    expect(book.sheets[1].pageLayout).toMatchObject(second);
    const pages = paginateSheet(book.active(), new PrintSetup(book.active().pageLayout));
    expect(pages.map(p => [p.sri, p.sci])).toEqual([[2, 2], [8, 2], [2, 5], [8, 5], [17, 2], [23, 2], [17, 5], [23, 5]]);
    expect(pages.every(p => p.titleRows.length === 2 && p.titleColumns.length === 2)).toBe(true);
  });

  it("rebuilds and reopens after tab renaming and reordering, then removes settings without stale aliases", () => {
    const book = parseXlsWorkbook(fixture());
    book.renameSheet(0, "销售'汇总");
    book.moveSheet(0, 1);
    const saved = save(book);
    expect(saved.sheets[0].pageLayout).toMatchObject(second);
    expect(saved.sheets[1].pageLayout).toMatchObject(first);
    expect(saved.sheets[1].getCell(0, 8)?.text).toBe("=Revenue+1");
    expect(saved.definedNames.map(n => n.name)).toEqual(["Revenue"]);
    Object.assign(saved.sheets[1].pageLayout, {
      printAreas: [], repeatRows: undefined, repeatColumns: undefined, rowBreaks: [], columnBreaks: [],
    });
    const again = save(saved);
    expect(again.sheets[0].pageLayout).toMatchObject(second);
    expect(again.sheets[1].pageLayout).toMatchObject({
      printAreas: [], repeatRows: undefined, repeatColumns: undefined, rowBreaks: [], columnBreaks: [],
    });
  });

  it("shifts ranges, titles and breaks with structural edits and undo", () => {
    const workbook = parseXlsWorkbook(fixture());
    const sheet = workbook.active();
    const engine = new FormulaEngine();
    engine.attach(workbook, true);
    const host = { workbook, sheet: () => sheet, engine: () => engine, afterChange() {} };
    const insert = new InsertRowCommand(host, 1, 2);
    const remove = new DeleteColumnCommand(host, 0, 1);
    insert.do();
    remove.do();
    const updated = save(workbook);
    expect(updated.sheets[0].pageLayout).toMatchObject({
      printAreas: ["A1:G17", "A20:G33"], repeatRows: [0, 3], repeatColumns: [0, 0],
      rowBreaks: [10, 25], columnBreaks: [4],
    });
    expect(updated.sheets[1].pageLayout).toMatchObject(second);
    remove.undo();
    insert.undo();
    expect(save(workbook).active().pageLayout).toMatchObject(first);
  });

  it("supports single cells, nonadjacent ranges, the last cell and sorted unique page breaks", () => {
    const book = Workbook.blank("Transactions");
    Object.assign(book.active().pageLayout, {
      printAreas: ["B2", "D2:E8", "IV65536"], repeatColumns: [1, 3],
      rowBreaks: [65535, 10, 10], columnBreaks: [255, 20, 20],
    });
    const saved = save(book).active();
    expect(saved.pageLayout).toMatchObject({
      printAreas: ["B2", "D2:E8", "IV65536"], repeatColumns: [1, 3],
      rowBreaks: [10, 65535], columnBreaks: [20, 255],
    });
    expect(saved.rows.len).toBe(65536);
    expect(saved.cols.len).toBe(256);
  });

  it("does not widen partial breaks or bind foreign print references to a local sheet", () => {
    const bytes = new CompoundFile(fixture()).read("Workbook")!;
    const stream = new BiffStream(bytes);
    let offset = 0;
    for (const r of stream.records(0)) {
      if (r.id === EOF) break;
      if (r.id === 0x85 && !offset) offset = r.view.getUint32(0, true);
      if (r.id === 0x18 && r.bytes[15] === 6 && r.view.getUint16(8, true) === 1) {
        // PtgMemFunc, PtgArea3d, then the zero-based ExternSheet index.
        r.view.setUint16(20, 1, true);
      }
    }
    for (const r of stream.records(offset)) {
      if (r.id === EOF) break;
      if (r.id === 0x1b) r.view.setUint16(4, 2, true);
    }
    const book = parseXlsWorkbook(writeCompoundFile(bytes));
    expect(book.active().pageLayout.printAreas).toEqual([]);
    expect(book.active().pageLayout.rowBreaks).toEqual([23]);
    expect(book.importWarnings.join()).toContain("打印区域");
    expect(book.importWarnings.join()).toContain("分页符");
    book.active().rows.setCellText(0, 0, "新名称");
    const warnings: string[] = [];
    writeXlsWorkbook(book, items => warnings.push(...items));
    expect(warnings).toEqual(book.importWarnings);
  });

  it("rejects invalid print ranges, out-of-bounds coordinates and excessive break counts", () => {
    for (const input of [{ printAreas: ["A1:IW2"] }, { printAreas: ["#REF!"] }, { repeatRows: [0, 65536] },
      { repeatColumns: [0, 256] }, { columnBreaks: [256] }, { rowBreaks: [65536] },
      { rowBreaks: Array.from({ length: 1027 }, (_, i) => i + 1) }]) {
      const book = Workbook.blank();
      Object.assign(book.active().pageLayout, input);
      expect(() => writeXlsWorkbook(book)).toThrow(/XLS|打印区域/);
    }
  });
});
