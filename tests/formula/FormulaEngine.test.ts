import { describe, expect, it } from "vitest";
import { FormulaEngine } from "../../src/formula/FormulaEngine";
import { shiftFormula } from "../../src/formula/shiftRefs";
import { Sheet } from "../../src/model/Sheet";
import { CellRange } from "../../src/model/CellRange";
import { Workbook } from "../../src/model/Workbook";

describe("formula engine", () => {
  it("spills UNIQUE results by row or column, handles blockers, and shrinks after edits", () => {
    const sheet = new Sheet("数据");
    const engine = new FormulaEngine();
    for (const [ri, value] of ["A", "a", "B"].entries()) sheet.rows.setCellText(ri, 0, value);
    sheet.rows.setCellText(0, 2, "=UNIQUE(A1:A3)");
    sheet.rows.setCellText(1, 2, "挡住");
    engine.recalculate(sheet);
    expect(sheet.getCell(0, 2)?.value).toBe("#SPILL!");
    expect(sheet.getCell(1, 2)?.text).toBe("挡住");
    sheet.rows.setCellText(1, 2, "");
    engine.recalculateAt([{ sheet, ri: 1, ci: 2 }]);
    expect(sheet.getCell(1, 2)?.value).toBe("B");
    expect(sheet.spills.blocks(CellRange.cell(1, 2))).toBe(true);
    sheet.rows.setCellText(2, 0, "a");
    engine.recalculateAt([{ sheet, ri: 2, ci: 0 }]);
    expect(sheet.getCell(1, 2)).toBeUndefined();

    sheet.rows.setCellText(0, 1, "B");
    sheet.rows.setCellText(1, 1, "C");
    sheet.rows.setCellText(0, 2, "=UNIQUE(A1:B2,TRUE,TRUE)");
    engine.recalculateAt([{ sheet, ri: 0, ci: 2 }]);
    expect(sheet.getCell(1, 3)?.value).toBe("C");
    sheet.rows.setCellText(0, 2, "");
    engine.recalculateAt([{ sheet, ri: 0, ci: 2 }]);
    expect(sheet.getCell(1, 3)).toBeUndefined();
  });
  it("evaluates arithmetic and functions", () => {
    const sheet = new Sheet("s");
    sheet.rows.setCellText(0, 0, "1");
    sheet.rows.setCellText(1, 0, "2");
    sheet.rows.setCellText(0, 1, "=A1+A2");
    sheet.rows.setCellText(1, 1, "=SUM(A1:A2)");
    sheet.rows.setCellText(2, 1, "=IF(A1>0,\"yes\",\"no\")");
    new FormulaEngine().recalculate(sheet);
    expect(sheet.getCell(0, 1)?.value).toBe(3);
    expect(sheet.getCell(1, 1)?.value).toBe(3);
    expect(sheet.getCell(2, 1)?.value).toBe("yes");
  });

  it("uses Excel operator precedence and parses scientific notation and quoted text", () => {
    const sheet = new Sheet("公式");
    const engine = new FormulaEngine();
    expect(engine.evaluateText(sheet, "=-2^2")).toBe(4);
    expect(engine.evaluateText(sheet, "=2^3^2")).toBe(64);
    expect(engine.evaluateText(sheet, "=(50+50)%*1.5E2")).toBe(150);
    expect(engine.evaluateText(sheet, '="a""b"&"c"')).toBe('a"bc');
    expect(engine.evaluateText(sheet, "=IFERROR(#DIV/0!,5)")).toBe(5);
    expect(shiftFormula("=($A$1+2)^2%", { type: "row", index: 0, count: 1 })).toBe("=($A$2+2)^(2%)");
  });

  it("distinguishes text, booleans, numbers, errors and empty formula results", () => {
    const sheet = new Sheet("类型");
    const engine = new FormulaEngine();
    sheet.rows.setCellText(0, 0, '="008"');
    sheet.rows.setCellText(1, 0, "=TRUE()");
    sheet.rows.setCellText(2, 0, "8");
    sheet.rows.setCellText(3, 0, '=""');
    sheet.rows.setCellText(4, 0, "=1/0");
    engine.recalculate(sheet);
    expect(engine.evaluateText(sheet, "=COUNT(A:A)")).toBe(1);
    expect(engine.evaluateText(sheet, "=COUNTA(A:A)")).toBe(5);
    expect(engine.evaluateText(sheet, '=COUNTIF(A1:A6,"*")')).toBe(2);
    expect(engine.evaluateText(sheet, "=SUM(A1:A4)")).toBe(8);
    expect(engine.evaluateText(sheet, "=SUM(A:A)")).toBe("#DIV/0!");
    expect(engine.evaluateText(sheet, "=ISBLANK(A4)")).toBe("FALSE");
    expect(engine.evaluateText(sheet, "=ISTEXT(A1)")).toBe("TRUE");
    expect(engine.evaluateText(sheet, "=AVERAGE(A1:A2)")).toBe("#DIV/0!");
    expect(engine.evaluateText(sheet, "=AVERAGE(A1:A3)")).toBe(8);
  });

  it("evaluates finance and text functions with Excel-style optional arguments", () => {
    const sheet = new Sheet("贷款");
    const engine = new FormulaEngine();
    expect(engine.evaluateText(sheet, "=ROUND(PMT(8%/12,10,10000),2)")).toBe(-1037.03);
    expect(engine.evaluateText(sheet, "=ROUND(PMT(8%/12,10,10000,,1),2)")).toBe(-1030.16);
    expect(engine.evaluateText(sheet, "=PV(0,12,-100)")).toBe(1200);
    expect(engine.evaluateText(sheet, "=FV(0,12,-100,-500)")).toBe(1700);
    expect(engine.evaluateText(sheet, '=TEXTJOIN("-",TRUE,"a",,"b")')).toBe("a-b");
  });

  it("uses shape-aware criteria, array products and lookup modes", () => {
    const sheet = new Sheet("统计");
    const engine = new FormulaEngine();
    for (const [index, name] of ["Cat", "CAT", "Car*"].entries()) {
      sheet.rows.setCellText(index, 0, name);
      sheet.rows.setCellText(index, 1, String(10 + 10 * index));
    }
    expect(engine.evaluateText(sheet, '=_xlfn.XLOOKUP("Cat",A1:A3,B1:B3,,0,-1)')).toBe(20);
    expect(engine.evaluateText(sheet, '=XLOOKUP("Car~*",A1:A3,B1:B3,,2)')).toBe(30);
    expect(engine.evaluateText(sheet, '=XLOOKUP(21,B1:B3,A1:A3,,-1,2)')).toBe("CAT");
    expect(engine.evaluateText(sheet, '=XLOOKUP("Dog",A1:A3,B1:B3,"找不到")')).toBe("找不到");
    expect(engine.evaluateText(sheet, '=SUMIFS(B1:B3,A1:A3,"ca?",B1:B3,">10")')).toBe(20);
    expect(engine.evaluateText(sheet, '=SUMIFS(B1:B3,A1:C1,"*")')).toBe("#VALUE!");
    expect(engine.evaluateText(sheet, '=AVERAGEIFS(B1:B3,A1:A3,"Dog")')).toBe("#DIV/0!");
    expect(engine.evaluateText(sheet, '=SUMPRODUCT((A1:A3="cat")*B1:B3)')).toBe(30);
  });

  it("recalculates formulas using implicit result ranges and transitive range dependencies", () => {
    const sheet = new Sheet("统计");
    const engine = new FormulaEngine();
    sheet.rows.setCellText(0, 0, "Cat");
    sheet.rows.setCellText(1, 0, "Cat");
    sheet.rows.setCellText(0, 1, "10");
    sheet.rows.setCellText(1, 1, "=D1*2");
    sheet.rows.setCellText(0, 2, '=SUMIF(A1:A2,"Cat",B1)');
    sheet.rows.setCellText(0, 3, "20");
    engine.recalculate(sheet);
    expect(sheet.getCell(0, 2)?.value).toBe(50);
    sheet.rows.setCellText(0, 3, "30");
    engine.recalculateAt([{ sheet, ri: 0, ci: 3 }]);
    expect(sheet.getCell(0, 2)?.value).toBe(70);
  });

  it("recalculates only the requested sheet using other sheets' cached values", () => {
    const book = Workbook.blank("报表");
    const summary = book.active();
    const data = book.addSheet("数据");
    summary.rows.setCellText(0, 0, "=数据!A1+2");
    data.rows.setCellText(0, 0, "=1+1");
    data.getCell(0, 0)!.value = 10;
    const engine = new FormulaEngine();
    engine.attach(book);
    engine.recalculateCurrentSheet(summary);
    expect(data.getCell(0, 0)?.value).toBe(10);
    expect(summary.getCell(0, 0)?.value).toBe(12);
    engine.recalculate(summary);
    expect(data.getCell(0, 0)?.value).toBe(2);
    expect(summary.getCell(0, 0)?.value).toBe(4);
  });

  it("detects circular references", () => {
    const sheet = new Sheet("s");
    sheet.rows.setCellText(0, 0, "=A2");
    sheet.rows.setCellText(1, 0, "=A1");
    new FormulaEngine().recalculate(sheet);
    expect(String(sheet.getCell(0, 0)?.value)).toContain("#CIRCLE");
  });

  it("evaluates GETPIVOTDATA from workbook table catalog", () => {
    const summary = new Sheet("汇总");
    const sales = new Sheet("销售表 2024");
    sales.table = "销售表";
    sales.filters = { 年份: 2024 };
    sales.rows.setCellText(1, 1, "150");
    summary.rows.setCellText(0, 0, '=GETPIVOTDATA("B2", "name=销售表", "年份=2024")');
    const book = new Workbook();
    book.sheets = [summary, sales];
    const engine = new FormulaEngine();
    engine.attach(book);
    engine.recalculate(summary);
    expect(summary.getCell(0, 0)?.value).toBe(150);
  });

  it("shifts refs after insert and delete", () => {
    expect(shiftFormula("=SUM(A2:A4)", { type: "row", index: 1, count: 1 })).toBe("=SUM(A3:A5)");
    expect(shiftFormula("=B1", { type: "column", index: 0, count: 1 })).toBe("=C1");
    expect(shiftFormula("=A2", { type: "row", index: 1, count: -1 })).toBe("=#REF!");
  });

  it("resolves cross-sheet Sheet1!A1", () => {
    const book = Workbook.blank("Sheet1");
    book.addSheet("Sheet2");
    book.sheets[0].rows.setCellText(0, 0, "9");
    book.sheets[1].rows.setCellText(0, 0, "=Sheet1!A1*2");
    const engine = new FormulaEngine();
    engine.attach(book);
    engine.recalculate(book.sheets[1]);
    expect(book.sheets[1].getCell(0, 0)?.value).toBe(18);
  });

  it("keeps cross-sheet formulas connected when a sheet is renamed", () => {
    const book = Workbook.blank("报表");
    const source = book.active();
    const summary = book.addSheet("汇总");
    source.rows.setCellText(0, 0, "9");
    summary.rows.setCellText(0, 0, `=报表!$A$1+'报表'!A1`);
    summary.rows.setCellText(0, 1, '="报表!A1"');
    const engine = new FormulaEngine();
    engine.attach(book);
    expect(book.renameSheet(0, "六月'数据")).toBe(true);
    engine.recalculate(summary);
    expect(summary.getCell(0, 0)).toMatchObject({ text: "='六月''数据'!$A$1+'六月''数据'!A1", value: 18 });
    expect(summary.getCell(0, 1)?.value).toBe("报表!A1");
  });

  it("preserves the active sheet when a preceding sheet is deleted", () => {
    const book = Workbook.blank();
    const active = book.addSheet("当前");
    book.addSheet("末尾");
    book.setActive(1);
    book.deleteSheet(0);
    expect(book.active()).toBe(active);
    expect(book.activeIndex).toBe(0);
  });

  it("concatenates with &", () => {
    const sheet = new Sheet("s");
    sheet.rows.setCellText(0, 0, "畅行");
    sheet.rows.setCellText(0, 1, `="编制单位:"&A1`);
    sheet.rows.setCellText(0, 2, `="a"&1+2`);
    new FormulaEngine().recalculate(sheet);
    expect(sheet.getCell(0, 1)?.value).toBe("编制单位:畅行");
    expect(sheet.getCell(0, 2)?.value).toBe("a3");
  });

  it("incremental recalc updates dependents only", () => {
    const book = Workbook.blank("S1");
    book.addSheet("S2");
    const engine = new FormulaEngine();
    engine.attach(book);
    const s1 = book.sheets[0];
    const s2 = book.sheets[1];
    s1.rows.setCellText(0, 0, "10");
    s1.rows.setCellText(0, 1, "=A1+1");
    s2.rows.setCellText(0, 0, "=S1!A1*2");
    s2.rows.setCellText(5, 5, "=1+1");
    engine.recalculate(s1);
    expect(s1.getCell(0, 1)?.value).toBe(11);
    expect(s2.getCell(0, 0)?.value).toBe(20);
    expect(s2.getCell(5, 5)?.value).toBe(2);

    s1.rows.setCellText(0, 0, "7");
    engine.recalculateAt([{ sheet: s1, ri: 0, ci: 0 }]);
    expect(s1.getCell(0, 0)?.value).toBe(7);
    expect(s1.getCell(0, 1)?.value).toBe(8);
    expect(s2.getCell(0, 0)?.value).toBe(14);
    expect(s2.getCell(5, 5)?.value).toBe(2);
    expect(engine.lastDirtyCount).toBeGreaterThan(0);
    expect(engine.lastDirtyCount).toBeLessThan(4);
  });
});
