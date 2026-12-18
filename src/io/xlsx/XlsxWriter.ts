import ExcelJS from "exceljs";
import { isFormula, type Cell } from "../../model/Cell";
import { cachedFormulaValue } from "../../formula/Evaluator";
import { scanFormulaRefs } from "../../formula/formulaRefs";
import { isErrorValue } from "../../formula/functions";
import type { BorderStyle, CellStyle } from "../../model/CellStyle";
import { formatPlainNumber, isTextFormat } from "../../model/NumberFormat";
import type { Sheet } from "../../model/Sheet";
import type { Workbook } from "../../model/Workbook";
import { DEFAULT_COL_WIDTH, PT_TO_PX } from "../../shared/constants";
import { xy2expr } from "../../shared/alphabet";
import { writeCellMarks } from "./cellMarks";
import { writeCheckmarks } from "./checkmarks";
import { cssToArgb } from "./excelColor";
import { writeEditables } from "./editables";
import { writeXlsxSheetParts } from "./sheetCharts";
import { legacyThreadText } from "./threadedComments";
import { writePageLayout } from "./pageLayout";
import { writeHomeStyles } from "./homeStyles";
import { writeExcelImages } from "./imageAnchor";
import { spillRange } from "../../model/FormulaSpills";

const COL_CHAR_PX = 8;

export class XlsxWriter {
  async write(book: Workbook, persistedCheckmarksOnly = false): Promise<ArrayBuffer> {
    const excel = new ExcelJS.Workbook();
    excel.calcProperties.fullCalcOnLoad = true;
    const firstSheet = book.sheets.findIndex(({ visibility }) => visibility === "visible");
    excel.views = [{
      x: 0, y: 0, width: 16000, height: 9000, visibility: "visible",
      firstSheet: Math.max(0, firstSheet), activeTab: book.activeIndex,
    }];
    const tableNames = new Set<string>();
    for (const sheet of book.sheets) {
      this.writeSheet(excel, sheet, tableNames);
    }
    writeCheckmarks(excel, book, persistedCheckmarksOnly);
    writeEditables(excel, book);
    writeCellMarks(excel, book);
    const buffer = await excel.xlsx.writeBuffer();
    return writeXlsxSheetParts(buffer as ArrayBuffer, book);
  }

  private writeSheet(excel: ExcelJS.Workbook, sheet: Sheet, tableNames: Set<string>): void {
    const worksheet = excel.addWorksheet(sheet.name || "Sheet1", { state: sheet.visibility });
    const layout = sheet.pageLayout;
    writePageLayout(excel, worksheet, layout);
    sheet.rows.each((ri, row) => {
      if (row.height !== undefined || row.hidden) {
        const excelRow = worksheet.getRow(ri + 1);
        excelRow.height = sheet.rows.getHeight(ri) / PT_TO_PX;
        if (row.hidden) excelRow.hidden = true;
      }
      if (!row.cells) {
        return;
      }
      for (const [key, cell] of Object.entries(row.cells)) {
        writeCell(worksheet, sheet, ri, Number(key), cell);
      }
    });
    for (const entry of sheet.spills.entries()) {
      entry.cells.forEach((row, ri) => row.forEach((cell, ci) => {
        if (ri || ci) worksheet.getCell(entry.ri + ri + 1, entry.ci + ci + 1).value = formulaResult(cell);
      }));
    }
    writeColumns(worksheet, sheet);
    for (const ref of sheet.merges.getData()) {
      if (ref.includes(":")) {
        worksheet.mergeCellsWithoutStyle(ref);
      }
    }
    writeExcelImages(excel, worksheet, sheet);
    const tableFilters = writeHomeStyles(worksheet, sheet, tableNames);
    if (sheet.autoFilter.ref && !tableFilters.has(sheet.autoFilter.ref)) {
      worksheet.autoFilter = sheet.autoFilter.ref;
    }
    const [fri, fci] = sheet.freeze;
    const flags = { showGridLines: layout.showGridLines, showRowColHeaders: layout.showHeadings, zoomScale: sheet.viewZoom };
    const style = sheet.viewMode === "normal" ? undefined : sheet.viewMode;
    worksheet.views = sheet.freezeIsActive()
      ? [{ ...flags, state: "frozen", xSplit: fci, ySplit: fri, topLeftCell: xy2expr(fci, fri),
        style: style === "pageBreakPreview" ? style : undefined }]
      : [{ ...flags, state: "normal", style }];
    for (const ri of sheet.autoFilter.hiddenRows) {
      const row = worksheet.getRow(ri + 1);
      row.hidden = true;
      if (row.height === undefined && !row.hasValues) row.height = sheet.rows.getHeight(ri) / PT_TO_PX;
    }
  }
}

function writeCell(worksheet: ExcelJS.Worksheet, sheet: Sheet, ri: number, ci: number, cell: Cell): void {
  const excelCell = worksheet.getCell(xy2expr(ci, ri));
  const text = cell.text ?? "";
  const style = cell.style === undefined ? undefined : sheet.styles[cell.style];
  if (cell.hyperlink && !cell.hyperlink.startsWith("#")) {
    excelCell.value = { text: text || cell.hyperlink, hyperlink: cell.hyperlink };
  } else if (isTextFormat(style?.numFmt)) {
    const literal = text !== ""
      ? text
      : typeof cell.value === "number"
        ? formatPlainNumber(cell.value)
        : cell.value !== undefined
          ? String(cell.value)
          : "";
    if (literal !== "") {
      excelCell.value = literal;
    }
  } else if (isFormula(text)) {
    const formula = cell.cachedFormula === text ? text.slice(1) : excelFormula(text.slice(1), sheet.name);
    const array = sheet.spills.atAnchor(ri, ci);
    const result = formulaResult(cell);
    excelCell.value = array ? { formula, result, shareType: "array", ref: spillRange(array).toString() } as ExcelJS.CellFormulaValue
      : { formula, result };
  } else if ((cell.formulaResult === "boolean" || cell.formulaResult === "error") && cell.value !== undefined) {
    excelCell.value = formulaResult(cell);
  } else if (typeof cell.value === "number" && Number.isFinite(cell.value)) {
    excelCell.value = cell.value;
  } else if (text !== "") {
    const n = Number(text);
    excelCell.value = Number.isFinite(n) && text.trim() !== "" ? n : text;
  }
  if (style) {
    applyStyle(excelCell, style);
  }
  if (sheet.pageLayout.font !== "Arial" && !style?.font?.name && (text || cell.value !== undefined)) {
    excelCell.font = { ...excelCell.font, name: sheet.pageLayout.font };
  }
  if (cell.comment) {
    excelCell.note = legacyThreadText(cell.comment);
  } else if (cell.note?.trim()) {
    excelCell.note = cell.note;
  }
}

function formulaResult(cell: Cell): ExcelJS.CellFormulaValue["result"] {
  if (cell.value === undefined) return undefined;
  const result = cachedFormulaValue(cell.value, cell.formulaResult);
  if (!isErrorValue(result)) return result ?? undefined;
  switch (result.error) {
    case "#N/A": case "#REF!": case "#NAME?": case "#DIV/0!": case "#NULL!": case "#VALUE!": case "#NUM!":
      return { error: result.error };
    case "#SPILL!": case "#CALC!":
      return { error: result.error } as unknown as ExcelJS.CellErrorValue;
    default:
      return result.error;
  }
}

function excelFormula(formula: string, sheetName: string): string {
  if (formula.includes("#")) {
    for (const ref of scanFormulaRefs(formula, sheetName, false).reverse()) {
      if (formula[ref.end] === "#" && !ref.range.multiple()) {
        formula = formula.slice(0, ref.start) + `_xlfn.ANCHORARRAY(${ref.raw})` + formula.slice(ref.end + 1);
      }
    }
  }
  return formula.replace(/"(?:[^"]|"")*"|'(?:[^']|'')*'|\b(?:_xlfn\.(?:_xlws\.)?)?(XLOOKUP|IFS|IFNA|SWITCH|XOR|CONCAT|TEXTJOIN|UNIQUE|SEQUENCE)(?=\s*\()/gi,
    (match, name?: string) => name ? `_xlfn.${name.toUpperCase()}` : match);
}

function applyStyle(excelCell: ExcelJS.Cell, style: CellStyle): void {
  if (style.locked === false || style.hidden) {
    excelCell.protection = { locked: style.locked !== false, hidden: style.hidden === true };
  }
  if (style.font || style.color || style.underline || style.strike) {
    excelCell.font = {
      name: style.font?.name,
      size: style.font?.size,
      bold: style.font?.bold,
      italic: style.font?.italic,
      underline: style.underline,
      strike: style.strike,
      color: style.color ? { argb: cssToArgb(style.color) } : undefined,
    };
  }
  if (style.align || style.valign || style.textwrap || style.indent || style.rotation) {
    excelCell.alignment = {
      horizontal: style.align,
      vertical: style.valign,
      wrapText: style.textwrap,
      indent: style.indent || undefined,
      textRotation: style.rotation || undefined,
    };
  }
  if (style.border) {
    excelCell.border = excelBorder(style.border);
  }
  if (style.bgcolor) {
    excelCell.fill = {
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: cssToArgb(style.bgcolor) },
    };
  }
  if (style.numFmt && !/^general$/i.test(style.numFmt.trim())) {
    excelCell.numFmt = style.numFmt;
  }
}

function excelBorder(border: BorderStyle): Partial<ExcelJS.Borders> {
  const out: Partial<ExcelJS.Borders> = {};
  (["top", "right", "bottom", "left"] as const).forEach((side) => {
    const item = border[side];
    if (!item) {
      return;
    }
    out[side] = {
      style: (item[0] as ExcelJS.BorderStyle) || "thin",
      color: { argb: cssToArgb(item[1] || "#000000") },
    };
  });
  const diagonal = border.diagonal;
  if (diagonal && (diagonal.up || diagonal.down)) {
    out.diagonal = {
      up: diagonal.up, down: diagonal.down,
      style: (diagonal.stroke[0] as ExcelJS.BorderStyle) || "thin",
      color: { argb: cssToArgb(diagonal.stroke[1] || "#000000") },
    };
  }
  return out;
}

function writeColumns(worksheet: ExcelJS.Worksheet, sheet: Sheet): void {
  const data = sheet.cols.getData();
  for (const [key, value] of Object.entries(data)) {
    if (key === "len" || !value || typeof value !== "object") {
      continue;
    }
    const { width, hidden } = value as { width?: number; hidden?: boolean };
    if (!hidden && (width === undefined || width === DEFAULT_COL_WIDTH)) continue;
    const column = worksheet.getColumn(Number(key) + 1);
    column.width = (width ?? DEFAULT_COL_WIDTH) / COL_CHAR_PX;
    if (hidden) column.hidden = true;
  }
}
