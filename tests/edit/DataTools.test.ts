import { describe, expect, it } from "vitest";
import ExcelJS from "exceljs";
import JSZip from "jszip";
import { FormulaEngine } from "../../src/formula/FormulaEngine";
import { Workbook } from "../../src/model/Workbook";
import { CellRange } from "../../src/model/CellRange";
import { parseTypedInput, writeParsedInput } from "../../src/model/InputParse";
import { validationAt } from "../../src/model/WorkbookMetadata";
import { ApplyAutoFilterCommand } from "../../src/edit/ApplyAutoFilterCommand";
import { ReplaceCellsCommand } from "../../src/edit/ReplaceCellsCommand";
import { sortByKeys } from "../../src/edit/sortCells";
import { compactRows, splitChanges, splitFields, splitRows, uniqueRows } from "../../src/edit/dataTools";
import { invalidEntry, isSupportedValidationFormula, numericInput, replaceValidation, validationFormula } from "../../src/edit/dataValidation";
import { prepareXlsxWorkbook } from "../../src/io/xlsx/prepareXlsxWorkbook";
import { XlsxWriter } from "../../src/io/xlsx/XlsxWriter";
import { packWorkbook, unpackWorkbook } from "../../src/io/workbookTransfer";

function setup(rows: string[][] = []) {
  const workbook = Workbook.blank("Data");
  const sheet = workbook.active();
  const engine = new FormulaEngine();
  engine.attach(workbook);
  rows.forEach((row, ri) => row.forEach((text, ci) => writeParsedInput(sheet, ri, ci, parseTypedInput(text))));
  engine.recalculate(sheet);
  const host = { workbook, sheet: () => sheet, engine: () => engine, afterChange() {} };
  const invalid = (text: string, ri = 0, ci = 0) => invalidEntry(workbook, sheet, [{ ri, ci, text }]);
  return { sheet, workbook, host, invalid };
}

describe("Data ribbon", () => {
  it("sorts on multiple keys, keeping equal records stable, blanks last and formulas relative", () => {
    const { sheet, host } = setup([["Group","Score"],["B","4"],["A","1"],["A","3","=B4*2"],["A","3","second"],["A",""]]);
    const range = CellRange.valueOf("A2:C6");
    const edit = new ReplaceCellsCommand(host, sortByKeys(sheet, range, [{column:0, order:"asc"},{column:1, order:"desc"}]));
    edit.do();
    expect(sheet.getCell(0,0)?.text).toBe("Group");
    expect(sheet.getCell(1,2)).toMatchObject({ text: "=B2*2", value: 6 });
    expect(sheet.getCell(2,2)?.text).toBe("second");
    expect(sheet.getCell(3,1)?.text).toBe("1");
    expect(sheet.getCell(4,1)).toBeUndefined();
    edit.undo();
    expect(sheet.getCell(3,2)?.text).toBe("=B4*2");
    edit.do();
    expect(sheet.getCell(5,0)?.text).toBe("B");
  });

  it("deduplicates on chosen columns, retaining the first record and untouched cells outside", () => {
    const { sheet, host } = setup([["a","1","x"],["A","2","y"],["b","3","z"]]);
    const range = CellRange.valueOf("A1:B3");
    expect(uniqueRows(sheet,range,[0,1])).toEqual([0,1,2]);
    const keep = uniqueRows(sheet,range,[0]);
    expect(keep).toEqual([0,2]);
    const edit = new ReplaceCellsCommand(host,compactRows(sheet,range,keep));
    edit.do();
    expect(sheet.getCell(1,1)?.text).toBe("3");
    expect(sheet.getCell(2,1)).toBeUndefined();
    expect(sheet.getCell(2,2)?.text).toBe("z");
    edit.undo();
    expect(sheet.getCell(1,1)?.text).toBe("2");
  });

  it("previews quoted delimiters and overlap, saving leading zeros and formulas as literal text", async () => {
    expect(splitFields('a||"b|c"|"a""b"', "|",true)).toEqual(["a","b|c",'a"b']);
    expect(splitFields("a::b::::c","::",false)).toEqual(["a","b","","c"]);
    const { sheet, workbook, host } = setup([['001,"a,b",=2+3',"old"],["002,z"]]);
    const { rows, range, overwrite } = splitRows(sheet,CellRange.valueOf("A1:A2"),",",false);
    expect(overwrite).toBe(true);
    expect(range.toString()).toBe("A1:C2");
    expect(sheet.getCell(0,1)?.text).toBe("old");
    const edit = new ReplaceCellsCommand(host,splitChanges(sheet,range,rows));
    edit.do();
    const excel = new ExcelJS.Workbook();
    await excel.xlsx.load(await new XlsxWriter().write(workbook));
    expect(excel.worksheets[0].getRow(1).values).toEqual([undefined,"001","a,b","=2+3"]);
    edit.undo();
    expect(sheet.getCell(0,1)?.text).toBe("old");
  });

  it("persists native two-clause filters and keeps them when sorting via the dropdown", async () => {
    const { sheet, workbook, host } = setup([["Name","Score"],["Apple","11"],["Banana","20"],["Pear","25"],["Apricot","10"]]);
    const filters = [
      { ci:0, operator:"custom-or", value:["equal","a*","equal","B?NANA"] },
      { ci:1, operator:"custom-and", value:["greaterThan","10","lessThanOrEqual","20"] },
    ];
    sheet.restoreFilter({ ref:"A1:B5",filters });
    expect([...sheet.autoFilter.hiddenRows]).toEqual([3,4]);
    const cmd = new ApplyAutoFilterCommand(host,1,"asc",undefined);
    cmd.do();
    expect(sheet.captureFilter().filters).toEqual(filters);
    cmd.undo();
    const bytes = await new XlsxWriter().write(workbook);
    const xml = await (await JSZip.loadAsync(bytes)).file("xl/worksheets/sheet1.xml")!.async("string");
    expect(xml).toContain('<customFilters and="1">');
    const book = await unpackWorkbook(packWorkbook(await prepareXlsxWorkbook(bytes)), new AbortController().signal);
    expect(book.active().captureFilter().filters).toEqual(filters);
    expect([...book.active().autoFilter.hiddenRows]).toEqual([3,4]);
  });

  it("compares percentages by raw value and treats blanks separately", () => {
    const { sheet } = setup([["Share"],["35%"],["65%"],[""]]);
    sheet.restoreFilter({ ref:"A1:A4",filters:[{ ci:0,operator:"custom-and",value:["greaterThan","0.5"] }] });
    expect([...sheet.autoFilter.hiddenRows]).toEqual([1,3]);
  });

  it("validates the proposed paste as one operation, including relative references", () => {
    const { sheet, workbook } = setup([["1","2"],["3","4"]]);
    expect(isSupportedValidationFormula("=B1>A1")).toBe(true);
    expect(isSupportedValidationFormula("=NOTIMPLEMENTED(B1)")).toBe(false);
    sheet.dataValidations = [{ attributes:{ type:"custom",sqref:"B1:B2" },formula1:"B1>A1" }];
    const paste = [{ri:1,ci:0,text:"8"},{ri:1,ci:1,text:"7"}];
    expect(invalidEntry(workbook,sheet,paste)).toEqual(paste[1]);
    expect(sheet.getCell(1,0)?.text).toBe("3");
    paste[1].text = "9";
    expect(invalidEntry(workbook,sheet,paste)).toBeUndefined();
  });

  it("checks integer, decimal, date and length rules and honors ignore blank", () => {
    const { sheet, invalid } = setup();
    for (const [type,a,b,good,bad] of [
      ["whole","0","10","7","7.5"],["decimal","0","1","0.5","-1"],
      ["date",String(numericInput("2026-01-01")),String(numericInput("2026-12-31")),"2026-01-31","2025-12-31"],
      ["textLength","1","2","你好","abc"],
    ]) {
      sheet.dataValidations = [{ attributes:{ type,sqref:"A1",allowBlank:"1" },formula1:a,formula2:b }];
      expect(invalid(good),type).toBeUndefined();
      expect(invalid(bad),type).toBeDefined();
      expect(invalid(""),type).toBeUndefined();
    }
  });

  it("retains list references and validates choices after XLSX save and reopen", async () => {
    const { sheet, workbook, invalid } = setup([["red"],["blue"]]);
    sheet.dataValidations = [{ attributes:{ type:"list",sqref:"B1:B2",showErrorMessage:"1" },formula1:"$A$1:$A$2" }];
    expect(invalid("RED",1,1)).toBeUndefined();
    expect(invalid("green",1,1)).toBeDefined();
    const bytes = await new XlsxWriter().write(workbook);
    const excel = new ExcelJS.Workbook();
    await excel.xlsx.load(bytes);
    expect(excel.worksheets[0].getCell("B2").dataValidation.formulae).toEqual(["$A$1:$A$2"]);
    const reloaded = await prepareXlsxWorkbook(bytes);
    expect(invalidEntry(reloaded,reloaded.active(),[{ri:1,ci:1,text:"green"}])).toBeDefined();
  });

  it("clears only overlapping validation cells and rebases relative rules", () => {
    const rules = [{ attributes:{ type:"custom",sqref:"A1:A5 C1:C5" },formula1:"A1>$D$1" }];
    const rest = replaceValidation(rules,CellRange.valueOf("A1:A2"));
    expect(validationAt(rest,1,0)).toBeUndefined();
    expect(validationAt(rest,2,0)?.formula1).toBe("A3>$D$1");
    expect(validationFormula(rest[0],3,2,"Data")).toBe("C4>$D$1");
    expect(rules[0].attributes.sqref).toBe("A1:A5 C1:C5");
  });
});
