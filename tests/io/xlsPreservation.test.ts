import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { SetCellTextCommand } from "../../src/edit/SetCellTextCommand";
import { InsertRowCommand } from "../../src/edit/InsertRowCommand";
import { FormulaEngine } from "../../src/formula/FormulaEngine";
import { setLocale } from "../../src/i18n/locale";
import { packWorkbook, unpackWorkbook } from "../../src/io/workbookTransfer";
import { BiffStream, EOF } from "../../src/io/xls/biff";
import { CompoundFile } from "../../src/io/xls/CompoundFile";
import { patchXlsValues } from "../../src/io/xls/patchValues";
import { parseXlsWorkbook } from "../../src/io/xls/readXlsWorkbook";
import { writeCompoundFile } from "../../src/io/xls/writeCompoundFile";
import { writeXlsWorkbook } from "../../src/io/xls/XlsWriter";
import { Workbook } from "../../src/model/Workbook";

function records(bytes: Uint8Array) {
  const stream = new BiffStream(bytes);
  const list = [];
  let sheet = 0;
  for (const record of stream.records(0)) {
    list.push(record);
    if (record.id === 0x85) sheet = record.view.getUint32(0, true);
    if (record.id === EOF) break;
  }
  for (const record of stream.records(sheet)) {
    list.push(record);
    if (record.id === EOF) break;
  }
  return list;
}

// Introduce an unmodelled BIFF record and a variable-argument function
// (NPV) without relying on the writer knowing how to generate either one.
function externalFile() {
  const book = Workbook.blank("预算");
  const rows = book.active().rows;
  rows.setCellText(0, 0, "11");
  rows.setCell(1, 0, { text: "=SUM(0.1,A1)", value: 10 });
  const data = new CompoundFile(writeXlsWorkbook(book)).read("Workbook")!;
  const list = records(data);
  const fn = list.find(record => record.id === 6)!;
  expect(fn.bytes.at(-4)).toBe(0x42);
  fn.view.setUint16(fn.bytes.length - 2, 11, true);
  const extra = list.find(record => record.id === 0x8d)!;
  new DataView(data.buffer, data.byteOffset).setUint16(extra.offset, 0x7f01, true);
  extra.view.setUint16(0, 0x1234, true);
  return writeCompoundFile(data);
}

function host(workbook: Workbook) {
  const engine = new FormulaEngine();
  engine.attach(workbook, true);
  return { workbook, sheet: () => workbook.active(), engine: () => engine, afterChange() {} };
}

async function transfer(input: ArrayBuffer) {
  const packed = packWorkbook(parseXlsWorkbook(input));
  return unpackWorkbook(structuredClone(packed), new AbortController().signal);
}

describe("XLS preservation on save", () => {
  it("patches only the original numeric field and keeps opaque records, formulas and cached results", async () => {
    const source = externalFile(), original = source.slice(0);
    const book = await transfer(source);
    expect(book.active().getCell(1, 0)).toMatchObject({ value: 10, xlsResultOnly: expect.any(String) });
    for (const value of [14, -123.25]) {
      new SetCellTextCommand(host(book), 0, 0, String(value)).do();
      const warnings: string[] = [];
      const saved = writeXlsWorkbook(book, items => warnings.push(...items));
      const data = new CompoundFile(original).read("Workbook")!;
      records(data).find(r => r.id === 0x203)!.view.setFloat64(6, value, true);
      expect(new Uint8Array(saved)).toEqual(new Uint8Array(writeCompoundFile(data)));
      expect(parseXlsWorkbook(saved).active().getCell(0, 0)?.value).toBe(value);
      expect(warnings).toHaveLength(1);
      expect(warnings[0]).toContain("原始公式已保留");
    }
    expect(new Uint8Array(book.xlsSource!)).toEqual(new Uint8Array(original));
  });

  it.each([["legacy-workbook", 1, 1], ["legacy-analysis", 1, 0]])("updates actual RK cells in %s and keeps unrelated bytes", async (name, ri, ci) => {
    const input = new Uint8Array(readFileSync(`tests/fixtures/${name}.xls`));
    const book = await transfer(input.buffer);
    new SetCellTextCommand(host(book), ri, ci, "-123.45").do();
    const result = new Uint8Array(writeXlsWorkbook(book));
    expect(result.length).toBe(input.length);
    expect(result.filter((byte, i) => input[i] !== byte).length).toBeLessThan(20);
    const reopened = parseXlsWorkbook(result.buffer);
    expect(reopened.active().getCell(ri, ci)?.value).toBe(-123.45);
    if (name === "legacy-workbook") expect(reopened.active().getCell(1, 2)?.value).toBeCloseTo(-103.45);
    new SetCellTextCommand(host(book), ri, ci, "1.23456789").do();
    expect(parseXlsWorkbook(writeXlsWorkbook(book)).active().getCell(ri, ci)?.value).toBe(1.23456789);
  });

  it("copies standalone local formula tokens when unrelated text or formatting requires a rebuild", async () => {
    const source = externalFile();
    const book = await transfer(source);
    const tokens = (file: ArrayBuffer) => records(new CompoundFile(file).read("Workbook")!)
      .find(r => r.id === 6)!.bytes.slice(22);
    book.active().rows.setCellText(0, 1, "unrelated");
    const warnings: string[] = [];
    const result = writeXlsWorkbook(book, items => warnings.push(...items));
    expect(tokens(result)).toEqual(tokens(source));
    expect(warnings.join()).toContain("0x7f01");
    expect(warnings.join()).toContain("原始公式已保留");
    expect(warnings.join()).not.toContain("原公式将丢失");
    const again = parseXlsWorkbook(result);
    again.active().rows.setHeight(0, 35);
    expect(tokens(writeXlsWorkbook(again))).toEqual(tokens(source));
  });

  it("never copies workbook-indexed opaque references across a rebuild", async () => {
    const data = new CompoundFile(externalFile()).read("Workbook")!;
    const fn = records(data).find(r => r.id === 6)!;
    // Replace the five-byte local reference with a name index absent from the workbook.
    fn.bytes.set([0x43, 1, 0, 0, 0], fn.bytes.length - 9);
    const book = await transfer(writeCompoundFile(data));
    book.active().rows.setCellText(0, 1, "edit");
    const warnings: string[] = [];
    const saved = writeXlsWorkbook(book, items => warnings.push(...items));
    expect(warnings.join()).toMatch(/原公式将丢失.*A2/);
    expect(records(new CompoundFile(saved).read("Workbook")!).some(r => r.id === 6)).toBe(false);
  });

  it("rebuilds after structural changes, reports precise losses and respects overwrite and undo", async () => {
    const book = await transfer(externalFile());
    const commands = host(book);
    const insert = new InsertRowCommand(commands, 1, 1);
    insert.do();
    function save() {
      const warnings: string[] = [];
      const saved = parseXlsWorkbook(writeXlsWorkbook(book, items => warnings.push(...items)));
      return { saved, warnings: warnings.join("\n") };
    }
    const result = save();
    expect(result.warnings).toContain("0x7f01");
    expect(result.warnings).toMatch(/预算.*1 个公式.*A3/);
    expect(result.saved.active().getCell(2, 0)?.value).toBe(10);
    const overwrite = new SetCellTextCommand(commands, 2, 0, "10");
    overwrite.do();
    expect(save().warnings).not.toContain("原公式");
    overwrite.undo();
    expect(save().warnings).toContain("A3");
    insert.undo();
    new SetCellTextCommand(commands, 0, 0, "17").do();
    expect(save().warnings).toContain("原始公式已保留");
  });

  it("retains imported formulas that require Excel to recalculate even on a full rebuild", async () => {
    const input = Workbook.blank();
    input.active().rows.setCellText(0, 0, "1");
    input.active().rows.setCell(1, 0, { text: "=COS(A1)", value: Math.cos(1), cachedFormula: "=COS(A1)" });
    input.active().rows.setCellText(2, 0, '=TEXT(A1,"0000")');
    const book = await transfer(writeXlsWorkbook(input));
    const sheet = book.active();
    sheet.rows.setCellText(0, 0, "2");
    sheet.rows.setCellText(0, 1, "新标题");
    new FormulaEngine().recalculate(sheet);
    const warnings: string[] = [];
    const saved = parseXlsWorkbook(writeXlsWorkbook(book, items => warnings.push(...items)));
    expect(saved.active().getCell(1, 0)).toMatchObject({ text: "=COS(A1)", cachedFormula: "=COS(A1)", value: Math.cos(1) });
    expect(saved.active().getCell(2, 0)).toMatchObject({ text: '=TEXT(A1,"0000")', value: "0002", formulaResult: "text" });
    expect(warnings.join()).toContain("重新计算");
  });

  it("preserves print setup and independent page records, warns only about unsupported controls and marks", async () => {
    const book = await transfer(new Uint8Array(readFileSync("tests/fixtures/legacy-workbook.xls")).buffer);
    const sheet = book.active();
    expect(sheet.xlsPrintRecords[0x14]).toBeDefined();
    const print = { paper: "A3", orientation: "portrait", scale: 0.85, fitWidth: 1, fitHeight: 2,
      printHeadings: true, printGridLines: true, margins: { top: 45, left: 67, right: 70, bottom: 50 } };
    Object.assign(sheet.pageLayout, print, { printAreas: ["A1:D8"], rowBreaks: [4], repeatRows: [0, 1] });
    sheet.setCellControl(3, 0, { kind: "switch" });
    sheet.setCellMark(3, 1, { verdict: "pass" });
    const warnings: string[] = [];
    const saved = parseXlsWorkbook(writeXlsWorkbook(book, items => warnings.push(...items)));
    expect(saved.active().pageLayout).toMatchObject({ ...print, printAreas: ["A1:D8"], rowBreaks: [4], repeatRows: [0, 1] });
    expect(saved.active().xlsPrintRecords).toEqual(sheet.xlsPrintRecords);
    expect(warnings.join()).toMatch(/销售数据.*控件.*标记/);
    expect(warnings.join()).not.toContain("打印");
    try {
      setLocale("en");
      const english: string[] = [];
      writeXlsWorkbook(book, items => english.push(...items));
      expect(english.join()).toMatch(/Cell controls.*Cell marks/);
      expect(english.join()).not.toContain("Print");
    } finally { setLocale("zh-CN"); }
  });
});

describe("XLS tab and label preservation", () => {
  const original = new Uint8Array(readFileSync("tests/fixtures/legacy-workbook.xls"));

  it("updates only the active tab and two worksheet selection flags", async () => {
    const book = await transfer(original.slice().buffer);
    book.setActive(1);
    const warnings: string[] = [];
    const bytes = new Uint8Array(writeXlsWorkbook(book, list => warnings.push(...list)));
    expect(warnings).toEqual([]);
    expect(bytes.length).toBe(original.length);
    expect(bytes.filter((v, i) => v !== original[i])).toHaveLength(3);
    expect(parseXlsWorkbook(bytes.buffer).activeIndex).toBe(1);
    const stream = new BiffStream(new CompoundFile(bytes.buffer).read("Workbook")!);
    const flags: number[] = [];
    for (const record of stream.records(0)) {
      if (record.id === EOF) break;
      if (record.id !== 0x85) continue;
      for (const item of stream.records(record.view.getUint32(0, true))) {
        if (item.id === EOF) break;
        if (item.id === 0x23e) flags.push(item.view.getUint16(0, true) & 0x600);
      }
    }
    expect(flags).toEqual([0, 0x600]);
    book.setActive(0);
    expect(new Uint8Array(writeXlsWorkbook(book))).toEqual(original);
  });

  it("combines literal text edits, a sheet switch and a cross-sheet recalculation without rebuilding", async () => {
    const book = await transfer(original.slice().buffer);
    const context = host(book);
    const title = new SetCellTextCommand(context, 0, 0, "西部销售总表");
    const code = new SetCellTextCommand(context, 1, 0, "00456");
    title.do();
    code.do();
    book.setActive(1);
    const update = new SetCellTextCommand(context, 0, 0, "34");
    update.do();
    const warnings: string[] = [];
    const bytes = new Uint8Array(writeXlsWorkbook(book, list => warnings.push(...list)));
    expect(warnings).toEqual([]);
    expect(bytes.length).toBe(original.length);
    expect(bytes.filter((v, i) => v !== original[i]).length).toBeLessThan(20);
    const reopened = await transfer(bytes.buffer);
    expect(reopened.activeIndex).toBe(1);
    expect(reopened.sheets[0].getCell(0, 0)?.text).toBe("西部销售总表");
    expect(reopened.sheets[0].getCell(1, 0)?.text).toBe("00456");
    expect(reopened.sheets[0].getCell(1, 2)?.value).toBe(514.25);
    expect(reopened.active().getCell(0, 0)?.value).toBe(34);
    update.undo();
    code.undo();
    title.undo();
    book.setActive(0);
    expect(new Uint8Array(writeXlsWorkbook(book))).toEqual(original);
  });

  it("does not truncate wide characters to fit an existing compressed label", async () => {
    const book = await transfer(original.slice().buffer);
    new SetCellTextCommand(host(book), 1, 0, "业务编号甲").do();
    expect(patchXlsValues(book)).toBeUndefined();
    expect(parseXlsWorkbook(writeXlsWorkbook(book)).active().getCell(1, 0)?.text).toBe("业务编号甲");
  });

  it.each([
    ["shared across sheets", "北京", "北京", "南京"],
    ["already in the table", "北京", "南京", "南京"],
    ["longer", "北京", "上海市", "北京市"],
    ["continued", "文".repeat(5000), "广州", "表".repeat(5000)],
  ])("rebuilds safely when a label is %s", async (_, before, other, after) => {
    const book = Workbook.blank("A");
    book.active().rows.setCellText(0, 0, before);
    book.addSheet("B").rows.setCellText(0, 0, other);
    book.setActive(0);
    const input = writeXlsWorkbook(book);
    const edited = await transfer(input.slice(0));
    const edit = new SetCellTextCommand(host(edited), 0, 0, after);
    edit.do();
    expect(patchXlsValues(edited)).toBeUndefined();
    const reopened = parseXlsWorkbook(writeXlsWorkbook(edited));
    expect(reopened.sheets[0].getCell(0, 0)?.text).toBe(after);
    expect(reopened.sheets[1].getCell(0, 0)?.text).toBe(other);
    edit.undo();
    expect(new Uint8Array(writeXlsWorkbook(edited))).toEqual(new Uint8Array(input));
  });
});
