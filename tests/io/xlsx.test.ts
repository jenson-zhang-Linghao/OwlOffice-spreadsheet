import { describe, expect, it } from "vitest";
import ExcelJS from "exceljs";
import JSZip from "jszip";
import { FormulaEngine } from "../../src/formula/FormulaEngine";
import { XlsxReader } from "../../src/io/xlsx/XlsxReader";
import { XlsxWriter } from "../../src/io/xlsx/XlsxWriter";
import { prepareXlsxWorkbook } from "../../src/io/xlsx/prepareXlsxWorkbook";
import { packWorkbook, unpackWorkbook } from "../../src/io/workbookTransfer";
import { type CellComment } from "../../src/model/CellComment";
import { CellRange } from "../../src/model/CellRange";
import { displayStyleForSheet } from "../../src/model/HomeStyles";
import { CHART_TYPES, resolveChartData, type SheetChart } from "../../src/model/SheetChart";
import { Workbook } from "../../src/model/Workbook";
import { validationOptions } from "../../src/formula/validationOptions";
import { ApplyBorderCommand } from "../../src/edit/ApplyBorderCommand";
import { visibleBorder } from "../../src/render/MergeBorder";

describe("xlsx import", () => {
  it("roundtrips custom lines, diagonals and perimeter borders on merged cells", async () => {
    const book = Workbook.blank();
    const sheet = book.active();
    const range = CellRange.valueOf("A1:B2");
    sheet.merge(range);
    sheet.rows.setCellText(0, 0, "合并");
    new ApplyBorderCommand({ sheet: () => sheet, engine: () => new FormulaEngine(), afterChange() {} }, range, {
      top: ["dashDot", "#ff0000"], bottom: ["double", "#0055aa"],
      diagonalDown: ["mediumDashed", "#774400"],
    }, "#000000").do();
    const buffer = await new XlsxWriter().write(book);
    const reopened = await new XlsxReader().read(buffer);
    const actual = reopened.active();
    expect(actual.merges.getFirstIncludes(1, 1)?.toString()).toBe("A1:B2");
    expect(actual.rawStyle(1, 1).border?.bottom).toEqual(["double", "#0055aa"]);
    expect(visibleBorder(actual, 0, 0)).toMatchObject({
      top: ["dashDot", "#ff0000"], bottom: ["double", "#0055aa"],
      diagonal: { down: true, stroke: ["mediumDashed", "#774400"] },
    });
  });

  it("keeps read-only recommendations, hidden sheet states and native sheet protection through the worker and save", async () => {
    const excel = new ExcelJS.Workbook();
    const hidden = excel.addWorksheet("数据源", { state: "hidden" });
    hidden.getCell("A1").value = 42;
    const sheet = excel.addWorksheet("表单");
    sheet.getCell("A1").value = { formula: "'数据源'!A1", result: 42 };
    sheet.getCell("A1").protection = { hidden: true };
    sheet.getCell("B1").protection = { locked: false };
    excel.addWorksheet("后台", { state: "veryHidden" });
    const zip = await JSZip.loadAsync(await excel.xlsx.writeBuffer());
    const workbook = "xl/workbook.xml";
    zip.file(workbook, (await zip.file(workbook)!.async("string")).replace(
      "<workbookPr", '<fileSharing readOnlyRecommended="1" userName="测试 &amp; 校对"/><workbookPr',
    ));
    const worksheet = "xl/worksheets/sheet2.xml";
    zip.file(worksheet, (await zip.file(worksheet)!.async("string")).replace(
      "</sheetData>", '</sheetData><sheetProtection sheet="1" password="ABCD" sort="0"/>',
    ));
    const prepared = await prepareXlsxWorkbook(await zip.generateAsync({ type: "arraybuffer" }));
    const book = await unpackWorkbook(packWorkbook(prepared), new AbortController().signal);
    expect(book.readOnlyRecommended).toBe(true);
    expect(book.active().name).toBe("表单");
    expect(book.visibleSheetIndices()).toEqual([1]);
    book.setActive(0);
    book.deleteSheet(1);
    expect(book.active().name).toBe("表单");
    expect(book.setSheetVisibility(1, "hidden")).toBe(false);
    expect(book.active().getCell(0, 0)?.value).toBe(42);
    expect(book.active().isCellContentHidden(0, 0)).toBe(true);
    expect(book.active().isCellLocked(0, 0)).toBe(true);
    expect(book.active().isCellLocked(0, 1)).toBe(false);
    const exported = await new XlsxWriter().write(book);
    const reopened = await prepareXlsxWorkbook(exported);
    expect(reopened.fileSharing).toEqual({ readOnlyRecommended: "1", userName: "测试 & 校对" });
    expect(reopened.sheets.map(({ visibility }) => visibility)).toEqual(["hidden", "visible", "veryHidden"]);
    expect(reopened.active().protection).toMatchObject({ sheet: "1", sort: "0", password: "ABCD" });
    expect(reopened.active().isCellContentHidden(0, 0)).toBe(true);
    expect(reopened.active().isCellLocked(0, 1)).toBe(false);
    expect(reopened.setSheetVisibility(0, "visible")).toBe(true);
    expect(reopened.setSheetVisibility(1, "hidden")).toBe(true);
    expect(reopened.active().name).toBe("数据源");
  });

  it("recalculates and reopens a native SEQUENCE with spill references", async () => {
    const excel = new ExcelJS.Workbook();
    const input = excel.addWorksheet("序列");
    input.getCell("A1").value = 2;
    const array = { formula: "_xlfn.SEQUENCE(A1,2,7,-2)", shareType: "array", ref: "B1:C2", result: 7 };
    input.getCell("B1").value = array;
    input.getCell("C1").value = 5;
    input.getCell("B2").value = 3;
    input.getCell("C2").value = 1;
    input.getCell("E1").value = { formula: "SUM(_xlfn.ANCHORARRAY(B1))", result: 16 };
    const book = await prepareXlsxWorkbook(new Uint8Array(await excel.xlsx.writeBuffer()).buffer);
    const sheet = book.active();
    expect(sheet.getCell(1, 1)?.value).toBe(3);
    expect(sheet.getCell(0, 4)?.value).toBe(16);
    const engine = new FormulaEngine();
    engine.attach(book, true);
    sheet.rows.setCellText(0, 0, "3");
    engine.recalculateAt([{ sheet, ri: 0, ci: 0 }]);
    expect(sheet.getCell(2, 2)?.value).toBe(-3);
    const reopened = await prepareXlsxWorkbook(await new XlsxWriter().write(book));
    expect(reopened.active().getCell(2, 2)?.value).toBe(-3);
    expect(reopened.active().getCell(0, 4)?.value).toBe(12);
  });

  it("keeps native color-scale rules and renders their interpolated colors", async () => {
    const excel = new ExcelJS.Workbook();
    const sheet = excel.addWorksheet("色阶");
    [1, 5, 9].forEach((value, i) => { sheet.getCell(i + 1, 1).value = value; });
    sheet.addConditionalFormatting({ ref: "A1:A3", rules: [{
      type: "colorScale", priority: 1, cfvo: [{ type: "min" }, { type: "max" }],
      color: [{ argb: "FFFF0000" }, { argb: "FF00FF00" }],
    }] });
    const book = await prepareXlsxWorkbook(new Uint8Array(await excel.xlsx.writeBuffer()).buffer);
    const style = displayStyleForSheet(book.active());
    expect([0, 1, 2].map((ri) => style(ri, 0).bgcolor)).toEqual(["#ff0000", "#808000", "#00ff00"]);
    const reopened = await prepareXlsxWorkbook(new Uint8Array(await new XlsxWriter().write(book)).buffer);
    expect(reopened.active().conditionalRules).toEqual(book.active().conditionalRules);
  });

  it("roundtrips native validation, workbook names and external and internal hyperlinks", async () => {
    const excel = new ExcelJS.Workbook();
    const input = excel.addWorksheet("数据");
    const options = excel.addWorksheet("候选项");
    options.getCell("A1").value = "通过";
    options.getCell("A2").value = "待定";
    input.getCell("A1").value = 10;
    input.getCell("A2").value = 20;
    excel.definedNames.add("数据!$A$1", "StartValue");
    excel.definedNames.add("数据!$A$1:$A$2", "Amounts");
    excel.definedNames.add("候选项!$A$1:$A$2", "Choices");
    input.getCell("B1").dataValidation = { type: "list", formulae: ['"通过,待定"'], showErrorMessage: true };
    input.getCell("B2").dataValidation = { type: "list", formulae: ["Choices"] };
    input.getCell("C1").value = { formula: "StartValue+1", result: 11 };
    input.getCell("C2").value = { formula: "SUM(Amounts)", result: 30 };
    input.getCell("D1").value = { text: "链接", hyperlink: "https://example.com/" };
    input.getCell("D2").value = "内部链接";
    const zip = await JSZip.loadAsync(await excel.xlsx.writeBuffer());
    const path = "xl/worksheets/sheet1.xml";
    zip.file(path, (await zip.file(path)!.async("string")).replace("</hyperlinks>",
      '<hyperlink ref="D2" location="&apos;候选项&apos;!A2" tooltip="跳转"/></hyperlinks>'));
    const book = await prepareXlsxWorkbook(await zip.generateAsync({ type: "arraybuffer" }));
    const loaded = await unpackWorkbook(packWorkbook(book), new AbortController().signal);
    const sheet = loaded.active();
    expect(sheet.getCell(0, 2)?.value).toBe(11);
    expect(sheet.getCell(1, 2)?.value).toBe(30);
    expect(sheet.getCellControlKind(1, 1)).toBe("dropdown");
    expect(validationOptions(loaded, sheet, "Choices")).toEqual(["通过", "待定"]);
    expect(sheet.getCell(0, 3)?.hyperlink).toBe("https://example.com/");
    expect(sheet.getCell(1, 3)).toMatchObject({ hyperlink: "#'候选项'!A2", hyperlinkTooltip: "跳转" });

    const engine = new FormulaEngine();
    engine.attach(loaded, true);
    sheet.rows.setCellText(0, 0, "12");
    engine.recalculateAt([{ sheet, ri: 0, ci: 0 }]);
    expect(sheet.getCell(0, 2)?.value).toBe(13);
    expect(sheet.getCell(1, 2)?.value).toBe(32);
    const bytes = await new XlsxWriter().write(loaded);
    const external = new ExcelJS.Workbook();
    await external.xlsx.load(bytes);
    expect(external.getWorksheet("数据")?.getCell("B1").dataValidation).toMatchObject({
      type: "list", formulae: ['"通过,待定"'], showErrorMessage: true,
    });
    expect(external.getWorksheet("数据")?.getCell("D1").hyperlink).toBe("https://example.com/");
    const reopened = await prepareXlsxWorkbook(new Uint8Array(bytes).buffer);
    expect(reopened.definedNames).toEqual(loaded.definedNames);
    expect(reopened.active().dataValidations).toEqual(sheet.dataValidations);
    expect(reopened.active().getCell(1, 3)?.hyperlink).toBe("#'候选项'!A2");
  });

  it("reopens native UNIQUE arrays without treating their cached children as blockers", async () => {
    const excel = new ExcelJS.Workbook();
    const input = excel.addWorksheet("数据");
    [10, 10, 20].forEach((value, index) => { input.getCell(index + 1, 1).value = value; });
    const nativeArray = { formula: "_xlfn.UNIQUE(A1:A3)", result: 10, ref: "C1:C2", shareType: "array" };
    input.getCell("C1").value = nativeArray;
    input.getCell("C2").value = 20;
    input.getCell("D1").value = { formula: "SUM(_xlfn.ANCHORARRAY(C1))", result: 30 };
    const buffer = new Uint8Array(await excel.xlsx.writeBuffer()).buffer;
    const book = await prepareXlsxWorkbook(buffer);
    const transferred = await unpackWorkbook(packWorkbook(book), new AbortController().signal);
    const sheet = transferred.active();
    expect(sheet.getCell(0, 2)?.value).toBe(10);
    expect(sheet.getCell(1, 2)?.value).toBe(20);
    expect(sheet.rows.getCell(1, 2)).toBeUndefined();
    expect(sheet.getCell(0, 3)?.value).toBe(30);
    sheet.rows.setCellText(0, 3, "=SUM(C1#)");
    const engine = new FormulaEngine();
    engine.attach(transferred, true);
    sheet.rows.setCellText(1, 0, "15");
    engine.recalculateAt([{ sheet, ri: 1, ci: 0 }, { sheet, ri: 0, ci: 3 }]);
    expect(sheet.getCell(1, 2)?.value).toBe(15);
    expect(sheet.getCell(2, 2)?.value).toBe(20);
    expect(sheet.getCell(0, 3)?.value).toBe(45);

    const bytes = await new XlsxWriter().write(transferred);
    const zip = await JSZip.loadAsync(bytes);
    const xml = await zip.file("xl/worksheets/sheet1.xml")!.async("string");
    expect(xml).toContain('<c r="C1" cm="1">');
    expect(xml).toContain('<f t="array" ref="C1:C3">_xlfn.UNIQUE(A1:A3)</f>');
    expect(xml).toContain('SUM(_xlfn.ANCHORARRAY(C1))');
    expect(await zip.file("xl/metadata.xml")!.async("string")).toContain("XLDAPR");
    const reopened = await prepareXlsxWorkbook(new Uint8Array(bytes).buffer);
    expect(reopened.active().getCell(2, 2)?.value).toBe(20);
    expect(reopened.active().getCell(0, 3)?.value).toBe(45);
  });

  it("reads values, formula, style, merge and sizes", async () => {
    const excel = new ExcelJS.Workbook();
    const sheet = excel.addWorksheet("收入");
    sheet.getColumn(1).width = 12;
    sheet.getRow(1).height = 24;
    sheet.getCell("A1").value = 10;
    sheet.getCell("A1").font = { bold: true, name: "Arial", size: 12 };
    sheet.getCell("A1").alignment = { horizontal: "center", vertical: "middle" };
    sheet.getCell("A1").fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFFFF00" } };
    sheet.getCell("B1").value = 20;
    sheet.getCell("C1").value = { formula: "A1+B1", result: 30 };
    sheet.getCell("A2").value = "合计";
    sheet.mergeCells("A2:B2");
    const buffer = await excel.xlsx.writeBuffer();

    const book = await new XlsxReader().read(buffer as ArrayBuffer);
    expect(book.sheets).toHaveLength(1);
    expect(book.sheets[0].name).toBe("收入");
    expect(book.sheets[0].getCell(0, 0)?.text).toBe("10");
    expect(book.sheets[0].getCell(0, 1)?.text).toBe("20");
    expect(book.sheets[0].getCell(0, 2)?.text).toBe("=A1+B1");
    expect(book.sheets[0].getCellStyle(0, 0).font?.bold).toBe(true);
    expect(book.sheets[0].getCellStyle(0, 0).align).toBe("center");
    expect(book.sheets[0].getCellStyle(0, 0).bgcolor?.toLowerCase()).toBe("#ffff00");
    expect(book.sheets[0].merges.getFirstIncludes(1, 1)?.toString()).toBe("A2:B2");
    expect(book.sheets[0].cols.getWidth(0)).toBeGreaterThan(60);
    expect(book.sheets[0].rows.getHeight(0)).toBeGreaterThan(20);
  });

  it("imports every worksheet", async () => {
    const excel = new ExcelJS.Workbook();
    excel.addWorksheet("一").getCell("A1").value = "a";
    excel.addWorksheet("二").getCell("A1").value = "b";
    const buffer = await excel.xlsx.writeBuffer();
    const book = await new XlsxReader().read(buffer as ArrayBuffer);
    expect(book.sheets.map((item) => item.name)).toEqual(["一", "二"]);
    expect(book.sheets[1].getCell(0, 0)?.text).toBe("b");
  });

  it("keeps formatted blanks and skips unstyled gaps in sparse sheets", async () => {
    const excel = new ExcelJS.Workbook();
    const source = excel.addWorksheet("稀疏数据");
    source.getColumn(3).numFmt = "0.00";
    source.getRow(2).font = { bold: true };
    source.getRow(500).height = 30;
    source.getRow(500).hidden = true;
    source.getCell("A1").value = "001";
    source.getCell("B1").value = 1;
    source.getCell("F1").numFmt = "0.0%";
    source.getCell("SR1").value = 123;
    source.getCell("E2").value = 456;
    const sheet = (await new XlsxReader().read(await excel.xlsx.writeBuffer() as ArrayBuffer)).active();

    expect(sheet.getCell(0, 0)?.text).toBe("001");
    expect(sheet.rawStyle(0, 0).numFmt).toBe("@");
    expect(sheet.getCell(0, 1)?.value).toBe(1);
    expect(sheet.rawStyle(0, 2).numFmt).toBe("0.00");
    expect(sheet.getCell(0, 3)).toBeUndefined();
    expect(sheet.rawStyle(0, 5).numFmt).toBe("0.0%");
    expect(sheet.rawStyle(1, 3).font?.bold).toBe(true);
    expect(sheet.getCell(0, 511)?.value).toBe(123);
    expect(sheet.rows.getCustomHeight(499)).toBe(40);
    expect(sheet.rows.isHidden(499)).toBe(true);
  });

  it("transfers prepared workbook metadata and keeps cross-sheet formulas editable", async () => {
    const book = Workbook.blank("汇总");
    book.protection.lockStructure = "1";
    const summary = book.active();
    const data = book.addSheet("数据");
    summary.rows.setCell(0, 0, { text: "=数据!A2*2", note: "跨表引用" });
    summary.rows.setCellText(0, 1, "=1/0");
    summary.showFormulas = true;
    summary.setFreeze(2, 1);
    summary.charts = [{
      id: 0, kind: "column", title: "统计", ref: "A1:B2", direction: "columns",
      legend: true, categories: true, headers: true, bounds: { x: 180, y: 50, width: 300, height: 200 },
    }];
    for (const [ri, text] of ["数值", "10", "20"].entries()) data.rows.setCellText(ri, 0, text);
    data.restoreFilter({ ref: "A1:A3", filters: [{ ci: 0, operator: "value-in", value: ["10"] }] });

    const prepared = await prepareXlsxWorkbook(await new XlsxWriter().write(book));
    const loaded = await unpackWorkbook(packWorkbook(prepared), new AbortController().signal);
    const [loadedSummary, loadedData] = loaded.sheets;
    expect(loaded.structureProtected).toBe(true);
    expect(loadedSummary.freeze).toEqual([2, 1]);
    expect(loadedSummary.showFormulas).toBe(true);
    expect(loadedSummary.charts).toEqual(summary.charts);
    expect(loadedSummary.getCell(0, 0)).toMatchObject({ value: 20, note: "跨表引用" });
    expect(loadedSummary.getCell(0, 1)).toMatchObject({ value: "#DIV/0!", formulaResult: "error" });
    expect(loadedData.autoFilter.hiddenRows).toEqual(new Set([2]));
    expect(loadedData.autoFilter.viewRows).toEqual(prepared.sheets[1].autoFilter.viewRows);

    const engine = new FormulaEngine();
    engine.attach(loaded, true);
    loadedData.rows.setCellText(1, 0, "12");
    engine.recalculateAt([{ sheet: loadedData, ri: 1, ci: 0 }]);
    expect(loadedSummary.getCell(0, 0)?.value).toBe(24);
    expect(engine.lastDirtyCount).toBe(2);
  });

  it("roundtrips values, formula, style and merge", async () => {
    const book = Workbook.blank("导出");
    const sheet = book.active();
    sheet.rows.setCellText(0, 0, "10");
    sheet.rows.setCellText(0, 1, "20");
    sheet.rows.setCellText(0, 2, "=A1+B1");
    sheet.applyStylePatch(CellRange.cell(0, 0), { font: { bold: true }, align: "center", bgcolor: "#ffff00" });
    sheet.rows.setCellText(1, 0, "合计");
    sheet.merge(CellRange.valueOf("A2:B2"));
    new FormulaEngine().recalculate(sheet);
    const buffer = await new XlsxWriter().write(book);
    const loaded = await new XlsxReader().read(buffer);
    expect(loaded.sheets[0].name).toBe("导出");
    expect(loaded.sheets[0].getCell(0, 0)?.text).toBe("10");
    expect(loaded.sheets[0].getCell(0, 2)?.text).toBe("=A1+B1");
    expect(loaded.sheets[0].getCellStyle(0, 0).font?.bold).toBe(true);
    expect(loaded.sheets[0].getCellStyle(0, 0).bgcolor?.toLowerCase()).toBe("#ffff00");
    expect(loaded.sheets[0].merges.getFirstIncludes(1, 1)?.toString()).toBe("A2:B2");
  });

  it("preserves native hidden rows and columns, their sizes, and an overlapping filter", async () => {
    const book = Workbook.blank("隐藏");
    const sheet = book.active();
    ["区域", "华南", "华北", "东北"].forEach((value, ri) => sheet.rows.setCellText(ri, 0, value));
    sheet.rows.setHeight(1, 31);
    sheet.rows.setHidden(1, true);
    sheet.rows.setHidden(8, true);
    sheet.cols.setWidth(2, 92);
    sheet.cols.setHidden(2, true);
    sheet.restoreFilter({ ref: "A1:A4", filters: [{ ci: 0, operator: "value-in", value: ["华北"] }] });

    const bytes = await new XlsxWriter().write(book);
    const zip = await JSZip.loadAsync(bytes);
    const xml = await zip.file("xl/worksheets/sheet1.xml")!.async("string");
    expect(xml).toMatch(/<row r="2"[^>]*hidden="1"/);
    expect(xml).toMatch(/<row r="9"[^>]*hidden="1"/);
    expect(xml).toMatch(/<col min="3" max="3"[^>]*hidden="1"/);

    const loaded = (await new XlsxReader().read(bytes)).active();
    expect(loaded.isRowHidden(3)).toBe(true);
    loaded.restoreFilter({ ref: "A1:A4", filters: [] });
    expect([...loaded.rows.hiddenIndexes()]).toEqual([1, 8]);
    expect(loaded.isRowHidden(3)).toBe(false);
    expect(loaded.cols.isHidden(2)).toBe(true);
    expect(loaded.cols.visibleWidth(2)).toBe(0);
    loaded.rows.setHidden(1, false);
    loaded.cols.setHidden(2, false);
    expect(loaded.visibleRowHeight(1)).toBe(31);
    expect(loaded.cols.visibleWidth(2)).toBe(92);
    expect(loaded.getCell(1, 0)?.text).toBe("华南");
  });

  it("preserves formula result types and the worksheet's native show-formulas setting", async () => {
    const book = Workbook.blank("公式");
    const sheet = book.active();
    sheet.showFormulas = true;
    sheet.rows.setCellText(0, 0, "8");
    sheet.rows.setCellText(0, 1, '=XLOOKUP(8,A1:A1,A1:A1)');
    sheet.rows.setCellText(0, 2, "=1/0");
    sheet.rows.setCellText(0, 3, "=TRUE()");
    sheet.rows.setCellText(0, 4, '="008"');
    sheet.rows.setCellText(0, 5, '=TEXTJOIN("",TRUE,"CONCAT(")');
    new FormulaEngine().recalculate(sheet);

    const buffer = await new XlsxWriter().write(book);
    const zip = await JSZip.loadAsync(buffer);
    const xml = await zip.file("xl/worksheets/sheet1.xml")!.async("string");
    expect(xml).toMatch(/<sheetView\b[^>]*showFormulas="1"/);
    expect(xml).toContain("_xlfn.XLOOKUP(");
    expect(xml).not.toContain("_xlfn.CONCAT(");
    const loaded = (await new XlsxReader().read(buffer)).active();
    expect(loaded.showFormulas).toBe(true);
    expect(loaded.getCell(0, 1)?.value).toBe(8);
    expect(loaded.getCell(0, 2)).toMatchObject({ value: "#DIV/0!", formulaResult: "error" });
    expect(loaded.getCell(0, 3)).toMatchObject({ value: "TRUE", formulaResult: "boolean" });
    expect(loaded.getCell(0, 4)).toMatchObject({ value: "008", formulaResult: "text" });
  });

  it("preserves native workbook structure protection and imported password metadata", async () => {
    const book = Workbook.blank("审阅");
    book.addSheet("数据");
    expect(book.setStructureProtection(true)).toBe(true);
    const xlsx = await new XlsxWriter().write(book);
    const zip = await JSZip.loadAsync(xlsx);
    const workbookXml = await zip.file("xl/workbook.xml")!.async("string");
    expect(workbookXml).toContain('<workbookProtection lockStructure="1"/>');
    const reader = new XlsxReader();
    const unprotected = await reader.read(xlsx);
    expect(unprotected.structureProtected).toBe(true);
    expect(unprotected.setStructureProtection(false)).toBe(true);
    expect((await reader.read(await new XlsxWriter().write(unprotected))).structureProtected).toBe(false);

    zip.file("xl/workbook.xml", workbookXml.replace('lockStructure="1"', 'lockStructure="true" workbookPassword="DAA7" lockWindows="1"'));
    const fromExcel = await reader.read(await zip.generateAsync({ type: "arraybuffer" }));
    expect(fromExcel.structurePasswordRequired).toBe(true);
    expect(fromExcel.setStructureProtection(false)).toBe(false);
    const reopened = await reader.read(await new XlsxWriter().write(fromExcel));
    expect(reopened.protection).toEqual({ lockStructure: "true", lockWindows: "1", workbookPassword: "DAA7" });
  });

  it("loads notes from package relationships even when their cells are absent from sheet data", async () => {
    const book = Workbook.blank("带注释");
    book.active().rows.getCellOrNew(6, 4).note = "仅注释";
    const zip = await JSZip.loadAsync(await new XlsxWriter().write(book));
    const comments = await zip.file("xl/comments1.xml")!.async("string");
    zip.remove("xl/comments1.xml");
    zip.file("xl/comments/comment1.xml", comments);
    const rels = "xl/worksheets/_rels/sheet1.xml.rels";
    zip.file(rels, (await zip.file(rels)!.async("string")).replace("../comments1.xml", "/xl/comments/comment1.xml"));
    const worksheet = "xl/worksheets/sheet1.xml";
    zip.file(worksheet, (await zip.file(worksheet)!.async("string")).replace(/<sheetData>.*?<\/sheetData>/s, "<sheetData/>"));

    const sheet = (await new XlsxReader().read(await zip.generateAsync({ type: "arraybuffer" }))).active();
    expect(sheet.getCell(6, 4)).toEqual({ note: "仅注释" });
  });

  it("saves comment threads, authors, and matching legacy placeholders beside ordinary notes", async () => {
    const book = Workbook.blank("批注");
    const sheet = book.active();
    const author = { id: "{00000000-0000-4000-8000-000000000001}", name: "李 & 张", providerId: "None", userId: "李 & 张" };
    const other = { id: "{00000000-0000-4000-8000-000000000002}", name: "王" };
    const rootId = "{00000000-0000-4000-8000-000000000003}";
    const replyId = "{00000000-0000-4000-8000-000000000004}";
    const thread: CellComment = {
      root: { id: rootId, author, text: "@王\n请核对 <¥10> _x000D_", date: "2026-01-01T00:00:01Z",
        mentions: [{ id: "{00000000-0000-4000-8000-000000000005}", person: other, start: 0, length: 2 }] },
      replies: [{ id: replyId, parentId: rootId, author: other, text: "已检查", date: "2026-01-01T00:02:00Z" }],
      resolved: true,
    };
    sheet.rows.setCell(2, 2, { comment: thread });
    sheet.rows.setCell(0, 0, { note: "既有注释" });

    const bytes = await new XlsxWriter().write(book);
    const zip = await JSZip.loadAsync(bytes);
    const threads = await zip.file("xl/threadedComments/threadedComment1.xml")!.async("string");
    const legacy = await zip.file("xl/comments1.xml")!.async("string");
    expect(threads).toContain(`parentId="${rootId}"`);
    expect(threads).toContain('done="1"');
    expect(threads).toContain("_x005F_x000D_");
    expect(legacy).toContain(`<author>tc=${rootId}</author>`);
    expect(legacy).toContain(`ref="C3" authorId="1" uid="${rootId}"`);

    const reader = new XlsxReader();
    const reopened = (await reader.read(bytes)).active();
    expect(reopened.getCell(2, 2)).toEqual({ comment: thread });
    expect(reopened.getCell(0, 0)).toEqual({ note: "既有注释" });

    zip.file("xl/comments1.xml", legacy.replace('ref="C3"', 'ref="D4"'));
    const moved = (await reader.read(await zip.generateAsync({ type: "arraybuffer" }))).active();
    expect(moved.getCell(3, 3)?.comment).toEqual(thread);
    expect(moved.getCell(2, 2)?.comment).toBeUndefined();
  });

  it.each([false, true])("roundtrips value filters in a range or table (table=%s)", async (table) => {
    const book = Workbook.blank("筛选");
    const sheet = book.active();
    sheet.rows.setCellText(1, 1, "商品");
    sheet.rows.setCellText(1, 2, "地区");
    sheet.rows.setCellText(2, 1, "甲");
    sheet.rows.setCellText(2, 2, "华北 & 东北");
    sheet.rows.setCellText(3, 1, "乙");
    sheet.rows.setCellText(3, 2, "华东");
    sheet.rows.setCellText(4, 1, "丙");
    if (table) sheet.styledTables = [{ ref: "B2:C5", name: "Table1", header: true, striped: true, theme: "TableStyleMedium2" }];
    sheet.restoreFilter({ ref: "B2:C5", filters: [{ ci: 2, operator: "value-in", value: ["华北 & 东北", ""] }] });
    const bytes = await new XlsxWriter().write(book);
    const zip = await JSZip.loadAsync(bytes);
    const xml = await zip.file(table ? "xl/tables/table1.xml" : "xl/worksheets/sheet1.xml")!.async("string");
    expect(xml).toContain('<filterColumn colId="1"><filters blank="1"><filter val="华北 &amp; 东北"/></filters></filterColumn>');

    const loaded = (await new XlsxReader().read(bytes)).active();
    expect(loaded.captureFilter().filters).toEqual([{ ci: 2, operator: "value-in", value: ["华北 & 东北", ""] }]);
    expect([...loaded.autoFilter.hiddenRows]).toEqual([3]);
  });

  it("roundtrips autofilter range", async () => {
    const book = Workbook.blank("筛");
    const sheet = book.active();
    sheet.rows.setCellText(0, 0, "城市");
    sheet.rows.setCellText(1, 0, "北京");
    sheet.autoFilter.setData({ ref: "A1:A2" });
    sheet.refreshFilterView();
    const buffer = await new XlsxWriter().write(book);
    const loaded = await new XlsxReader().read(buffer);
    expect(loaded.sheets[0].autoFilter.active()).toBe(true);
    expect(loaded.sheets[0].autoFilter.ref).toBe("A1:A2");
  });

  it("roundtrips Home alignment, conditional formatting and native tables", async () => {
    const book = Workbook.blank("销售");
    const sheet = book.active();
    sheet.rows.setCellText(0, 0, "城市");
    sheet.rows.setCellText(0, 1, "销量");
    sheet.rows.setCellText(1, 0, "北京");
    sheet.rows.setCellText(1, 1, "=4+8");
    sheet.rows.setCellText(2, 0, "北京");
    sheet.rows.setCellText(2, 1, "2");
    sheet.styledTables = [{ ref: "A1:B3", name: "Table1", theme: "TableStyleMedium2", header: true, striped: true }];
    sheet.conditionalRules = [
      { ref: "B2:B3", kind: "greaterThan", first: 10, fill: "#fccccc" },
      { ref: "A3", kind: "duplicate", scope: "A2:A3" },
      { ref: "A2", kind: "text", first: "北" },
    ];
    sheet.applyStylePatch(CellRange.valueOf("B2"), { indent: 2, rotation: -45, underline: "double" });
    new FormulaEngine().recalculate(sheet);

    const xlsx = await new XlsxWriter().write(book);
    const loaded = (await new XlsxReader().read(xlsx)).active();
    expect(loaded.getCell(1, 1)?.text).toBe("=4+8");
    expect(loaded.getCellStyle(1, 1)).toMatchObject({ indent: 2, rotation: -45, underline: "double" });
    expect(loaded.styledTables).toEqual(sheet.styledTables);
    expect(loaded.autoFilter.ref).toBe("A1:B3");
    expect(loaded.conditionalRules).toMatchObject(sheet.conditionalRules);
    const renderStyle = displayStyleForSheet(loaded);
    expect(renderStyle(0, 0).bgcolor).toBe("#245980");
    expect(renderStyle(1, 1).bgcolor).toBe("#fccccc");
    expect(renderStyle(2, 0).bgcolor).toBe("#fce0e4");
    expect(renderStyle(2, 1).bgcolor).toBe("#ffffff");
    expect(loaded.getCellStyle(1, 1).bgcolor).toBe("#ffffff");
  });

  it("roundtrips frozen panes", async () => {
    const book = Workbook.blank("冻");
    book.active().setFreeze(1, 1);
    book.active().viewZoom = 150;
    book.active().viewMode = "pageBreakPreview";
    const second = book.addSheet("第二页");
    second.viewZoom = 75;
    second.viewMode = "pageLayout";
    const buffer = await new XlsxWriter().write(book);
    const loaded = await new XlsxReader().read(buffer);
    expect(loaded.sheets[0].freeze).toEqual([1, 1]);
    expect(loaded.sheets.map(({ viewZoom }) => viewZoom)).toEqual([150, 75]);
    expect(loaded.sheets.map(({ viewMode }) => viewMode)).toEqual(["pageBreakPreview", "pageLayout"]);
  });

  it("roundtrips an explicit white fill separately from no fill", async () => {
    const book = Workbook.blank();
    const sheet = book.active();
    sheet.rows.setCellText(0, 0, "白色填充");
    sheet.rows.setCellText(0, 1, "无填充");
    sheet.applyStylePatch(CellRange.cell(0, 0), { bgcolor: "#ffffff" });
    sheet.applyStylePatch(CellRange.cell(0, 1), { bgcolor: "#ffdddd" });
    sheet.applyStylePatch(CellRange.cell(0, 1), { bgcolor: undefined });
    const loaded = (await new XlsxReader().read(await new XlsxWriter().write(book))).active();
    expect(loaded.rawStyle(0, 0).bgcolor).toBe("#ffffff");
    expect(loaded.rawStyle(0, 1).bgcolor).toBeUndefined();
  });

  it("roundtrips page layout as native Excel settings", async () => {
    const book = Workbook.blank("销售'日报");
    const sheet = book.active();
    const other = book.addSheet("第二张表");
    sheet.setFreeze(1, 2);
    sheet.rows.setCellText(0, 0, "销售");
    const background = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aA1sAAAAASUVORK5CYII=";
    Object.assign(sheet.pageLayout, {
      paper: "A5", orientation: "portrait", margins: { left: 61, right: 23, top: 31, bottom: 44 },
      scale: 0.85, fitWidth: 2, fitHeight: 0, printAreas: ["A1:F30", "H2"],
      repeatRows: [0, 1], repeatColumns: [0, 2], rowBreaks: [6, 12], columnBreaks: [4],
      showGridLines: false, showHeadings: false, printGridLines: true, printHeadings: true,
      background,
    });
    other.pageLayout.printAreas = ["C2:D8"];
    const buffer = await new XlsxWriter().write(book);
    const zip = await JSZip.loadAsync(buffer);
    const workbook = await zip.file("xl/workbook.xml")!.async("string");
    expect(workbook).toContain('name="_xlnm.Print_Area" localSheetId="0"');
    expect(workbook).toContain("&apos;销售&apos;&apos;日报&apos;!$A$1:$F$30,&apos;销售&apos;&apos;日报&apos;!$H$2:$H$2");
    const xml = await zip.file("xl/worksheets/sheet1.xml")!.async("string");
    expect(xml).toContain('<pageSetUpPr fitToPage="1"');
    expect(xml).toContain('<colBreaks count="1" manualBreakCount="1"><brk id="4" min="0" max="1048575" man="1"/>');
    expect(xml.indexOf("<rowBreaks")).toBeLessThan(xml.indexOf("<colBreaks"));
    expect(xml.indexOf("<colBreaks")).toBeLessThan(xml.indexOf("<picture"));
    const loaded = await new XlsxReader().read(buffer);
    expect(loaded.sheets[0].freeze).toEqual([1, 2]);
    expect(loaded.sheets[0].pageLayout).toEqual(sheet.pageLayout);
    expect(loaded.sheets[1].pageLayout.printAreas).toEqual(["C2:D8"]);
  });

  it("writes editable chart parts alongside existing images and reloads chart settings", async () => {
    const book = Workbook.blank("产量'日报");
    const sheet = book.active();
    const other = book.addSheet("第二张表");
    const png = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aA1sAAAAASUVORK5CYII=";
    sheet.images.add({ id: 0, url: png, options: { left: 85, top: 35, width: 25, height: 20 } });
    for (const active of [sheet, other]) {
      [["月份", "数量"], ["一月", "5"], ["二月", "12"]].forEach((row, ri) => {
        row.forEach((value, ci) => active.rows.setCellText(ri, ci, value));
      });
      new FormulaEngine().recalculate(active);
    }
    const base: SheetChart = {
      id: 0, kind: "column", legend: true, title: "销量 < 预期", ref: "A1:B3", direction: "columns",
      categories: true, headers: true, bounds: { x: 190, y: 58, width: 380, height: 225 },
    };
    sheet.charts = CHART_TYPES.map(({ id: kind }, id) => ({ ...base, id, kind }));
    other.charts = [{ ...base, kind: "line", legend: false }];
    other.rows.getCellOrNew(1, 0).note = "与图表共存的备注";

    const buffer = await new XlsxWriter().write(book);
    const zip = await JSZip.loadAsync(buffer);
    const chart = await zip.file("xl/charts/humpChart1.xml")!.async("string");
    expect(chart).toContain("产量&apos;&apos;日报&apos;!$B$2:$B$3");
    expect(chart).toContain("销量 &lt; 预期");
    const drawing = await zip.file("xl/drawings/drawing1.xml")!.async("string");
    expect(drawing).toContain("<xdr:pic>");
    expect(drawing.match(/<xdr:graphicFrame\b/g)).toHaveLength(CHART_TYPES.length);
    const second = await zip.file("xl/worksheets/sheet2.xml")!.async("string");
    expect(second).toContain("<drawing ");
    const reopened = await new XlsxReader().read(buffer);
    expect(reopened.sheets[0].images.size()).toBe(1);
    expect(reopened.sheets[0].charts).toEqual(sheet.charts);
    expect(reopened.sheets[1].charts).toEqual(other.charts);
    expect(reopened.sheets[1].getCell(1, 0)?.note).toBe("与图表共存的备注");

    // Other spreadsheet writers may declare the drawing namespace as the default.
    const thirdPartyDrawing = "xl/drawings/humpCharts2.xml";
    const unprefixed = (await zip.file(thirdPartyDrawing)!.async("string"))
      .replaceAll("<xdr:", "<").replaceAll("</xdr:", "</").replace("xmlns:xdr=", "xmlns=")
      .replace(/ descr="[^"]*"/g, "");
    zip.file(thirdPartyDrawing, unprefixed);
    const thirdParty = await new XlsxReader().read(await zip.generateAsync({ type: "arraybuffer" }));
    expect(thirdParty.sheets[1].charts).toEqual(other.charts);
  });

  it("imports prefixed spreadsheet XML and chart relationships outside the standard chart folder", async () => {
    const book = Workbook.blank("看板");
    const sheet = book.active();
    const data = book.addSheet("实验'明细");
    sheet.rows.setCellText(0, 0, "看板");
    [
      ["月份", "甲", "辅助", "乙"],
      ["一月", "0.75", "999", "0.9"],
      ["二月", "0.82", "998", "0.93"],
    ].forEach((row, ri) => row.forEach((value, ci) => data.rows.setCellText(ri, ci, value)));
    const binding = (column: "B" | "D") => ({
      categories: { sheet: data.name, ref: "A2:A3" },
      values: { sheet: data.name, ref: `${column}2:${column}3` },
      title: { sheet: data.name, ref: `${column}1` },
    });
    const chart: SheetChart = {
      id: 0, title: "两组实验", kind: "radar", legend: true, ref: "", direction: "columns",
      headers: false, categories: false, bounds: { x: 80, y: 40, width: 380, height: 240 },
      bindings: [binding("B"), binding("D")],
      format: { legendPosition: "b", valueAxis: { numberFormat: "0%", min: 0.5, max: 1 }, series: [{ color: "#a05c43", dash: "dash" }] },
    };
    sheet.charts = [chart];
    const zip = await JSZip.loadAsync(await new XlsxWriter().write(book));
    for (const name of ["xl/workbook.xml", "xl/styles.xml", "xl/sharedStrings.xml", "xl/worksheets/sheet1.xml", "xl/worksheets/sheet2.xml"]) {
      const xml = await zip.file(name)!.async("string");
      zip.file(name, xml.replace(/<(\/?)([\w.-]+)(?=[\s/>])/g, "<$1s:$2").replace('xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"', 'xmlns:s="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'));
    }
    const drawing = "xl/drawings/humpCharts1.xml";
    zip.file(drawing, (await zip.file(drawing)!.async("string")).replace(/ descr="[^"]*"/g, ""));
    const original = "xl/charts/humpChart1.xml";
    const nested = "xl/drawings/charts/humpChart1.xml";
    zip.file(nested, await zip.file(original)!.async("string"));
    zip.remove(original);
    const rels = "xl/drawings/_rels/humpCharts1.xml.rels";
    zip.file(rels, (await zip.file(rels)!.async("string")).replace("../charts/", "charts/"));
    zip.file("[Content_Types].xml", (await zip.file("[Content_Types].xml")!.async("string")).replace(original, nested));

    const reader = new XlsxReader();
    const loaded = await reader.read(await zip.generateAsync({ type: "arraybuffer" }));
    expect(loaded.sheets.map((entry) => entry.name)).toEqual(["看板", "实验'明细"]);
    const decoded = loaded.sheets[0].charts[0];
    expect(decoded).toMatchObject({ ...chart, format: { ...chart.format, series: [{ color: "#a05c43", dash: "dash" }, {}] } });
    const drawData = () => resolveChartData(loaded.sheets[0], decoded, (name) => loaded.sheetNamed(name));
    expect(drawData().labels).toEqual(["一月", "二月"]);
    expect(drawData().series.map(({ name, values }) => ({ name, values }))).toEqual([
      { name: "甲", values: [0.75, 0.82] },
      { name: "乙", values: [0.9, 0.93] },
    ]);
    loaded.sheets[1].rows.setCellText(1, 3, "0.95");
    const roundtrip = await new XlsxWriter().write(loaded);
    const saved = await JSZip.loadAsync(roundtrip);
    const chartXml = await saved.file(original)!.async("string");
    expect(chartXml).toContain("$D$2:$D$3");
    expect(chartXml).toContain("<c:v>0.95</c:v>");
    expect(chartXml).toContain('formatCode="0%"');
    expect(chartXml).toContain('<a:prstDash val="dash"/>');
    const savedBook = await reader.read(roundtrip);
    expect(savedBook.active().name).toBe(data.name);
    expect(savedBook.sheets[0].charts[0]).toEqual(decoded);
  });

  it("roundtrips a floating image", async () => {
    const png = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";
    const book = Workbook.blank("图");
    book.active().images.add({
      id: 0,
      url: png,
      options: { left: 160, top: 90, width: 40, height: 20, scaleX: 2, scaleY: 2 },
    });
    const buffer = await new XlsxWriter().write(book);
    const loaded = await new XlsxReader().read(buffer);
    expect(loaded.sheets[0].images.size()).toBe(1);
    const image = loaded.sheets[0].images.list()[0];
    expect(image.url).toContain("base64");
    expect(image.options.width * (image.options.scaleX ?? 1)).toBeGreaterThan(10);
  });

  async function nativeCharts(...options: Partial<SheetChart>[]) {
    const book = Workbook.blank("Sales");
    const sheet = book.active();
    [["Period", "Sales", "Size", "Rate"], ["1", "100", "5", "0.1"], ["2", "150", "8", "0.3"]]
      .forEach((row, ri) => row.forEach((value, ci) => sheet.rows.setCellText(ri, ci, value)));
    new FormulaEngine().recalculate(sheet);
    sheet.charts = options.map((option, id) => ({
      id, kind: "column", title: "Sales", legend: true, ref: "A1:D3",
      direction: "columns", headers: true, categories: true, bounds: { x: 120, y: 20, width: 380, height: 225 },
      ...option,
    }));
    const zip = await JSZip.loadAsync(await new XlsxWriter().write(book));
    const drawing = "xl/drawings/humpCharts1.xml";
    zip.file(drawing, (await zip.file(drawing)!.async("string")).replace(/ descr="[^"]*"/g, ""));
    return zip;
  }

  it("keeps column/line series, their axes and data references without application metadata", async () => {
    const format = {
      xAxis: { title: "Month" }, valueAxis: { title: "Sales" }, secondaryAxis: { title: "Rate", numberFormat: "0%" },
      showValues: true, series: [{}, { linearTrend: true, errorPercent: 5 }, {}],
    };
    const zip = await nativeCharts({ kind: "combo", columnCount: 1, secondary: true, format },
      { kind: "combo", columnCount: 2 });
    const book = await prepareXlsxWorkbook(await zip.generateAsync({ type: "arraybuffer" }));
    const [dual, single] = book.active().charts;
    expect(dual).toMatchObject({ kind: "combo", columnCount: 1, secondary: true, ref: "A1:D3", format });
    expect(single.secondary).toBeUndefined();
    const saved = await JSZip.loadAsync(await new XlsxWriter().write(book));
    const xml = await saved.file("xl/charts/humpChart1.xml")!.async("string");
    expect(xml.match(/<c:valAx>/g)).toHaveLength(2);
    expect(xml.match(/<c:lineChart>.*?<\/c:lineChart>/s)?.[0].match(/<c:ser>/g)).toHaveLength(2);
    expect(xml).toContain("$D$2:$D$3");
    expect(xml).toContain('<c:trendlineType val="linear"/>');
    expect(xml).toContain('<c:errValType val="percentage"/>');
    expect(xml).toContain('<c:showVal val="1"/>');
    const other = await saved.file("xl/charts/humpChart2.xml")!.async("string");
    expect(other.match(/<c:valAx>/g)).toHaveLength(1);
    expect(other.match(/<c:barChart>.*?<\/c:barChart>/s)?.[0].match(/<c:ser>/g)).toHaveLength(2);
  });

  it("roundtrips stacked lines and areas, all rings, scatter curves and radar fills", async () => {
    const options = [
      { kind: "line", grouping: "stacked" }, { kind: "area", grouping: "percentStacked" },
      { kind: "doughnut" }, { kind: "scatter", format: { scatterStyle: "smoothMarker" } },
      { kind: "radar", format: { radarStyle: "filled" } },
    ] as const;
    const zip = await nativeCharts(...options);
    const book = await prepareXlsxWorkbook(await zip.generateAsync({ type: "arraybuffer" }));
    expect(book.active().charts).toMatchObject(options);
    const saved = await JSZip.loadAsync(await new XlsxWriter().write(book));
    const rings = await saved.file("xl/charts/humpChart3.xml")!.async("string");
    expect(rings.match(/<c:ser>/g)).toHaveLength(3);
    expect(rings).toContain("$D$2:$D$3");
  });

  it("keeps bubble size references live across edits and saves", async () => {
    const zip = await nativeCharts({ kind: "bubble", ref: "A1:C3" });
    const book = await prepareXlsxWorkbook(await zip.generateAsync({ type: "arraybuffer" }));
    const sheet = book.active();
    const chart = sheet.charts[0];
    expect(chart).toMatchObject({ kind: "bubble", ref: "A1:C3" });
    expect(resolveChartData(sheet, chart).series[0]).toMatchObject({ values: [100, 150], sizes: [5, 8] });
    sheet.rows.setCellText(1, 2, "25");
    new FormulaEngine().recalculate(sheet);
    expect(resolveChartData(sheet, chart).series[0].sizes).toEqual([25, 8]);
    const saved = await JSZip.loadAsync(await new XlsxWriter().write(book));
    const xml = await saved.file("xl/charts/humpChart1.xml")!.async("string");
    expect(xml).toMatch(/<c:bubbleSize>.*\$C\$2:\$C\$3.*<c:v>25<\/c:v>/s);
  });

  it("retains unsupported embedded chart XML and style through worker transfer and repeated saves", async () => {
    const zip = await nativeCharts({ kind: "pie" });
    const path = "xl/charts/humpChart1.xml";
    const xml = (await zip.file(path)!.async("string")).replaceAll("c:pieChart", "c:pie3DChart");
    zip.file(path, xml);
    zip.file("xl/charts/style1.xml", "<style/>");
    zip.file("xl/charts/_rels/humpChart1.xml.rels",
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + '<Relationship Id="rId8" Type="http://schemas.microsoft.com/office/2011/relationships/chartStyle" Target="style1.xml"/></Relationships>');
    const prepared = await prepareXlsxWorkbook(await zip.generateAsync({ type: "arraybuffer" }));
    const book = await unpackWorkbook(packWorkbook(prepared), new AbortController().signal);
    expect(book.importWarnings.join("")).toContain("暂不支持预览");
    expect(book.active().charts).toHaveLength(0);
    book.active().rows.setCellText(6, 4, "new");
    const reloaded = await prepareXlsxWorkbook(await new XlsxWriter().write(book));
    expect(reloaded.active().preservedCharts).toHaveLength(1);
    expect(reloaded.active().preservedCharts[0].xml).toBe(xml);
    const saved = await JSZip.loadAsync(await new XlsxWriter().write(reloaded));
    expect(await saved.file("xl/charts/preservedChart1.xml")!.async("string")).toBe(xml);
    expect(await saved.file("xl/charts/chartAsset1_0.xml")!.async("string")).toBe("<style/>");
    expect(await saved.file("xl/charts/_rels/preservedChart1.xml.rels")!.async("string")).toContain('Id="rId8"');
  });

  it.each(["stacked", "percentStacked"] as const)("roundtrips a native %s column chart without application metadata", async (grouping) => {
    const book = Workbook.blank();
    const sheet = book.active();
    sheet.rows.setCellText(0, 0, "3");
    sheet.rows.setCellText(0, 1, "7");
    new FormulaEngine().recalculate(sheet);
    sheet.charts = [{
      id: 0, kind: "column", title: "堆积", legend: true, ref: "A1:B1",
      direction: "columns", headers: false, categories: false, bounds: { x: 120, y: 20, width: 380, height: 225 },
    }];
    const zip = await JSZip.loadAsync(await new XlsxWriter().write(book));
    const chart = "xl/charts/humpChart1.xml";
    zip.file(chart, (await zip.file(chart)!.async("string")).replace('val="clustered"', `val="${grouping}"`));
    const drawing = "xl/drawings/humpCharts1.xml";
    zip.file(drawing, (await zip.file(drawing)!.async("string")).replace(/ descr="[^"]*"/g, ""));
    const loaded = await prepareXlsxWorkbook(await zip.generateAsync({ type: "arraybuffer" }));
    expect(loaded.active().charts[0]).toMatchObject({ kind: "column", grouping });
    const saved = await JSZip.loadAsync(await new XlsxWriter().write(loaded));
    const xml = await saved.file(chart)!.async("string");
    expect(xml).toContain(`<c:grouping val="${grouping}"/>`);
    expect(xml).toContain('<c:overlap val="100"/>');
  });
});
