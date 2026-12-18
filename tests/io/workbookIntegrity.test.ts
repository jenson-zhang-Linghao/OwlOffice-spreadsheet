import { describe, expect, it } from "vitest";
import ExcelJS from "exceljs";
import JSZip from "jszip";
import { FormulaEngine } from "../../src/formula/FormulaEngine";
import { Workbook } from "../../src/model/Workbook";
import { InsertRowCommand } from "../../src/edit/InsertRowCommand";
import { DeleteRowCommand } from "../../src/edit/DeleteRowCommand";
import { InsertColumnCommand } from "../../src/edit/InsertColumnCommand";
import { DeleteColumnCommand } from "../../src/edit/DeleteColumnCommand";
import { ApplyAutoFilterCommand } from "../../src/edit/ApplyAutoFilterCommand";
import { displayStyleForSheet } from "../../src/model/HomeStyles";
import { prepareXlsxWorkbook } from "../../src/io/xlsx/prepareXlsxWorkbook";
import { XlsxWriter } from "../../src/io/xlsx/XlsxWriter";
import { packWorkbook, unpackWorkbook } from "../../src/io/workbookTransfer";

function setup() {
  const workbook = Workbook.blank("Data");
  const data = workbook.active();
  const report = workbook.addSheet("Sales Report");
  const engine = new FormulaEngine();
  engine.attach(workbook);
  const host = { workbook, sheet: () => data, engine: () => engine, afterChange() {} };
  return { data, report, workbook, engine, host };
}

async function importWorkbook(excel: ExcelJS.Workbook) {
  const bytes = new Uint8Array(await excel.xlsx.writeBuffer()).buffer;
  return unpackWorkbook(packWorkbook(await prepareXlsxWorkbook(bytes)), new AbortController().signal);
}

async function saved(book: Workbook) {
  const excel = new ExcelJS.Workbook();
  await excel.xlsx.load(await new XlsxWriter().write(book));
  return excel.worksheets[0];
}

describe("workbook integrity", () => {
  it("shifts only targeted references and restores metadata and other sheets on undo", async () => {
    const { workbook, data, report, engine, host } = setup();
    data.rows.setCellText(1, 0, "100");
    report.rows.setCellText(1, 0, "10");
    report.rows.setCellText(2, 0, "50");
    report.rows.setCellText(0, 1, "=Data!$A$2");
    report.rows.getCellOrNew(0, 0).hyperlink = "#Data!A2";
    data.rows.setCellText(0, 2, "='Sales Report'!A2");
    workbook.definedNames = [{ name: "TotalBase", formula: "Data!$A$2" }];
    data.dataValidations = [{ attributes: { type: "list", sqref: "B2 D2:D4" }, formula1: '"A2,B2"' }];
    report.dataValidations = [{ attributes: { type: "list", sqref: "G2" }, formula1: "Data!$A$2:$A$4" }];
    engine.recalculate(data);
    const cmd = new InsertRowCommand(host, 1, 1);
    cmd.do();
    expect(report.getCell(0, 1)).toMatchObject({ text: "=Data!$A$3", value: 100 });
    expect(data.getCell(0, 2)).toMatchObject({ text: "='Sales Report'!A2", value: 10 });
    expect(report.getCell(0, 0)?.hyperlink).toBe("#Data!A3");
    expect(workbook.definedNames[0].formula).toBe("Data!$A$3");
    expect(data.dataValidations[0]).toMatchObject({ attributes: { sqref: "B3 D3:D5" }, formula1: '"A2,B2"' });
    expect(report.dataValidations[0].formula1).toBe("Data!$A$3:$A$5");
    cmd.undo();
    expect(report.getCell(0, 1)?.text).toBe("=Data!$A$2");
    expect(report.getCell(0, 0)?.hyperlink).toBe("#Data!A2");
    expect(workbook.definedNames[0].formula).toBe("Data!$A$2");
    expect(data.dataValidations[0].attributes.sqref).toBe("B2 D2:D4");
    cmd.do();
    const reloaded = await prepareXlsxWorkbook(await new XlsxWriter().write(workbook));
    expect(reloaded.sheets[1].getCell(0, 1)).toMatchObject({ text: "=Data!$A$3", value: 100 });
  });

  it("shrinks partially deleted ranges and invalidates only entirely deleted ones", () => {
    const { data, report, host } = setup();
    data.rows.setCellText(1, 0, "100");
    data.rows.setCellText(2, 0, "300");
    data.rows.setCellText(0, 3, "=SUM(A2:A3)");
    report.rows.setCellText(0, 1, "=SUM(Data!$A$2:$A$3)");
    const cmd = new DeleteRowCommand(host, 1, 1);
    cmd.do();
    expect(data.getCell(0, 3)?.value).toBe(300);
    expect(report.getCell(0, 1)?.value).toBe(300);
    new DeleteRowCommand(host, 1, 1).do();
    expect(report.getCell(0, 1)?.value).toBe("#REF!");
  });

  it("handles column boundaries, embedded strings, absolute references and stacked undos", () => {
    const { report, host } = setup();
    report.rows.setCellText(0, 0, '=SUM(Data!$A1:C$2)+LEN("Data!B1")');
    const insert = new InsertColumnCommand(host, 1, 1);
    const remove = new DeleteColumnCommand(host, 2, 2);
    insert.do();
    expect(report.getCell(0, 0)?.text).toBe('=SUM(Data!$A1:D$2)+LEN("Data!B1")');
    remove.do();
    expect(report.getCell(0, 0)?.text).toBe('=SUM(Data!$A1:B$2)+LEN("Data!B1")');
    remove.undo();
    insert.undo();
    expect(report.getCell(0, 0)?.text).toBe('=SUM(Data!$A1:C$2)+LEN("Data!B1")');
  });

  it("moves whole column ranges, leaving strings, external sources and text cells alone", () => {
    const { report, data, host } = setup();
    report.rows.setCellText(0, 0, "=SUM(Data!$A:$C)");
    report.rows.setCellText(0, 1, "=SUM('[External.xlsx]Data'!A1)");
    data.rows.setCellText(0, 0, '=A1');
    data.rows.getCellOrNew(0, 0).style = data.addStyle({ numFmt: "@" });
    new InsertColumnCommand(host, 0, 1).do();
    expect(report.getCell(0, 0)?.text).toBe("=SUM(Data!$B:$D)");
    expect(report.getCell(0, 1)?.text).toBe("=SUM('[External.xlsx]Data'!A1)");
    expect(data.getCell(0, 1)?.text).toBe("=A1");
  });

  it("does not reconnect old references to a new sheet with the same name", async () => {
    const { workbook, report, engine } = setup();
    report.rows.setCellText(0, 0, "=Data!A2");
    workbook.definedNames = [{ name: "TotalBase", formula: "Data!$A$2" }];
    workbook.deleteSheet(0);
    workbook.addSheet("Data").rows.setCellText(1, 0, "9000");
    engine.recalculate(report);
    expect(report.getCell(0, 0)).toMatchObject({ text: "=#REF!", value: "#REF!" });
    expect(workbook.definedNames[0].formula).toBe("#REF!");
    expect((await saved(workbook)).getCell("A1").formula).toBe("#REF!");
  });

  it("preserves cached values of unsupported imports while recomputing known functions and real errors", async () => {
    const excel = new ExcelJS.Workbook();
    const sheet = excel.addWorksheet("Sales");
    sheet.addRows([[30], [10], [20]]);
    const formulas = ["SUBTOTAL(9,A1:A3)", "_xlfn.LET(x,A1,x*2)", 'INDIRECT("A1")', "SUM(A1:A3)", "1/0"];
    formulas.forEach((formula, i) => { sheet.getCell(i + 1, 2).value = { formula, result: [60, 60, 30, 99, 99][i] }; });
    const book = await importWorkbook(excel);
    expect(book.importWarnings.join("")).toContain("公式");
    const result = await saved(book);
    for (const [i, formula] of formulas.entries()) {
      expect(result.getCell(i + 1, 2).value).toEqual({ formula, result: [60, 60, 30, 60, { error: "#DIV/0!" }][i] });
    }
    book.active().rows.setCellText(0, 1, "=A1+1");
    new FormulaEngine().recalculate(book.active());
    expect(book.active().getCell(0, 1)?.value).toBe(31);
  });

  it("keeps cached zero and nested unsupported results, including after editing their inputs", async () => {
    const excel = new ExcelJS.Workbook();
    const sheet = excel.addWorksheet("Source");
    sheet.getCell("A1").value = 6;
    sheet.getCell("B1").value = { formula: "IFERROR(SUBTOTAL(9,A1:A2),99)", result: 6 };
    sheet.getCell("C1").value = { formula: "SUBTOTAL(9,A2:A3)", result: 0 };
    sheet.getCell("D1").value = { formula: "B1+5", result: 11 };
    const book = await importWorkbook(excel);
    const s = book.active();
    s.rows.setCellText(0, 0, "20");
    new FormulaEngine().recalculate(s);
    expect(s.getCell(0, 1)?.value).toBe(6);
    expect(s.getCell(0, 2)?.value).toBe(0);
    expect(s.getCell(0, 3)?.value).toBe(11);
    const out = await saved(book);
    expect(out.getCell("C1").result).toBe(0);
    expect(out.getCell("B1").formula).toBe("IFERROR(SUBTOTAL(9,A1:A2),99)");
  });

  it("persists filter dropdown sorting with related cells and translated formulas", async () => {
    const { data, workbook, engine, host } = setup();
    [["Price","Code","Total"],["30","C","=A2*2"],["10","A","=A3*2"],["20","B","=A4*2"]]
      .forEach((row, ri) => row.forEach((value, ci) => data.rows.setCellText(ri, ci, value)));
    engine.recalculate(data);
    data.autoFilter.ref = "A1:C4";
    const cmd = new ApplyAutoFilterCommand(host, 0, "asc", ["10", "30"]);
    cmd.do();
    const sheet = await saved(workbook);
    expect(sheet.getCell("A2").value).toBe(10);
    expect(sheet.getCell("B2").value).toBe("A");
    expect(sheet.getCell("C2").value).toEqual({ formula: "A2*2", result: 20 });
    expect(sheet.getRow(3).hidden).toBe(true);
    cmd.undo();
    expect(data.getCell(1, 0)?.value).toBe(30);
    expect(data.autoFilter.hiddenRows.size).toBe(0);
    cmd.do();
    expect(data.getCell(1, 0)?.value).toBe(10);
  });

  it("preserves multi-area relative conditions, stop flags and rule anchors through structural edits", async () => {
    const excel = new ExcelJS.Workbook();
    const sheet = excel.addWorksheet("Values");
    sheet.addRows([["Price"],[30],[10],[20]]);
    sheet.addConditionalFormatting({ ref: "A2 A4", rules: [
      { type: "expression", formulae: ["$A2>15"], priority: 4, style: { font: { italic: true } } },
    ] });
    const zip = await JSZip.loadAsync(await excel.xlsx.writeBuffer());
    const path = "xl/worksheets/sheet1.xml";
    zip.file(path, (await zip.file(path)!.async("string")).replace("<cfRule ", '<cfRule stopIfTrue="1" '));
    const initial = await prepareXlsxWorkbook(await zip.generateAsync({ type: "arraybuffer" }));
    const book = await unpackWorkbook(packWorkbook(initial), new AbortController().signal);
    const s = book.active();
    expect(s.conditionalRules.map((r) => r.first)).toEqual(["$A2>15", "$A4>15"]);
    const engine = new FormulaEngine();
    engine.attach(book);
    const insert = new InsertRowCommand({ sheet: () => s, engine: () => engine, workbook: book, afterChange() {} }, 1, 1);
    insert.do();
    expect(s.conditionalRules.map((r) => r.first)).toEqual(["$A3>15", "$A5>15"]);
    expect(displayStyleForSheet(s)(4, 0).font?.italic).toBe(true);
    const output = await JSZip.loadAsync(await new XlsxWriter().write(book));
    expect((await output.file(path)!.async("string")).match(/stopIfTrue="1"/g)).toHaveLength(2);
    insert.undo();
    expect(s.conditionalRules[0]).toMatchObject({ ref: "A2", first: "$A2>15", stopIfTrue: true });
  });

  it("retains expression formatting, evaluates relative references and keeps the original style", async () => {
    const excel = new ExcelJS.Workbook();
    const sheet = excel.addWorksheet("Sales");
    sheet.addRows([["Price"],[30],[10],[20]]);
    sheet.addConditionalFormatting({ ref: "A2:A4", rules: [
      { type: "expression", formulae: ["A2>15"], priority: 1, style: { font: { bold: true } } },
    ] });
    const book = await importWorkbook(excel);
    const style = displayStyleForSheet(book.active());
    expect(style(1, 0).font?.bold).toBe(true);
    expect(style(2, 0).font?.bold).not.toBe(true);
    const native = await saved(book);
    expect((native as ExcelJS.Worksheet & { conditionalFormattings: unknown[] }).conditionalFormattings).toMatchObject([{ ref: "A2:A4", rules: [
      { type: "expression", formulae: ["A2>15"], priority: 1, style: { font: { bold: true } } },
    ] }]);
  });
});
