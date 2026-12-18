import { openXlsxArchive } from "./sheetCharts";
import { readExcelPageLayout } from "./pageLayout";
import { normalizeSheetZoom } from "../../shared/sheetZoom";
import { normalizeSheetViewMode } from "../../model/SheetView";
import ExcelJS from "exceljs";
import { Lexer } from "../../formula/Lexer";
import { Parser } from "../../formula/Parser";
import { storeFormulaValue, supportedExpression } from "../../formula/Evaluator";
import { isSpillFormula } from "../../formula/dynamicArrays";
import type { Cell } from "../../model/Cell";
import { CellRange } from "../../model/CellRange";
import { normalizeStyle, type Align, type BorderStyle, type CellStyle, type VAlign } from "../../model/CellStyle";
import { formatPlainNumber, isGeneralFormat, isTextFormat } from "../../model/NumberFormat";
import { Sheet } from "../../model/Sheet";
import { Workbook } from "../../model/Workbook";
import { xy2expr } from "../../shared/alphabet";
import { DEFAULT_COL_LEN, DEFAULT_ROW_LEN, PT_TO_PX } from "../../shared/constants";
import { excelColorToCss, type ExcelColor } from "./excelColor";
import { applyCellMarksToWorkbook, isCellMarksSheet, readCellMarks } from "./cellMarks";
import { applyCheckmarksToWorkbook, isCheckmarksSheet, readCheckmarks } from "./checkmarks";
import { applyEditablesToWorkbook, hasEditablesSheet, isEditablesSheet, readEditControlEnabled, readEditables } from "./editables";
import { readHomeStyles } from "./homeStyles";
import { readExcelImages } from "./imageAnchor";

const COL_CHAR_PX = 8;
const UNSTYLED: Partial<ExcelJS.Style> = {};

// ExcelJS 4.4's public includeEmpty iterators allocate cells and rows for gaps.
// Its sparse storage also includes explicitly styled blanks and empty hidden rows.
type SparseWorksheet = ExcelJS.Worksheet & {
  _rows?: Array<ExcelJS.Row | undefined>;
  _merges?: Record<string, { range: string }>;
};
type SparseRow = ExcelJS.Row & {
  _cells?: Array<ExcelJS.Cell | undefined>;
  style?: Partial<ExcelJS.Style>;
};

export class XlsxReader {
  static async peekCheckmarks(buffer: ArrayBuffer): Promise<number> {
    const excel = new ExcelJS.Workbook();
    const archive = await openXlsxArchive(buffer);
    await excel.xlsx.load(archive.input, { ignoreNodes: ["dataValidations"] });
    return readCheckmarks(excel).length;
  }

  async read(buffer: ArrayBuffer): Promise<Workbook> {
    const excel = new ExcelJS.Workbook();
    const archive = await openXlsxArchive(buffer);
    await excel.xlsx.load(archive.input, { ignoreNodes: ["dataValidations"] });
    const book = new Workbook();
    book.sheets = [];
    excel.eachSheet((worksheet) => {
      if (isCheckmarksSheet(worksheet.name) || isEditablesSheet(worksheet.name) || isCellMarksSheet(worksheet.name)) {
        return;
      }
      book.sheets.push(this.readSheet(excel, worksheet, book.importWarnings));
    });
    if (book.sheets.length === 0) {
      book.sheets.push(new Sheet("Sheet1"));
    }
    book.activeIndex = 0;
    const marks = readCheckmarks(excel);
    applyCellMarksToWorkbook(book, readCellMarks(excel));
    applyCheckmarksToWorkbook(book, marks);
    applyEditablesToWorkbook(book, readEditables(excel));
    book.editControlConfigured = hasEditablesSheet(excel);
    if (book.editControlConfigured) {
      const enabled = readEditControlEnabled(excel);
      book.keepEditables = enabled;
      book.enforceEditLock = enabled;
    }
    for (const sheet of book.sheets) {
      sheet.refreshFilterView();
    }
    await archive.readSheetParts(book);
    book.ensureVisibleActiveSheet();
    return book;
  }

  private readSheet(excel: ExcelJS.Workbook, worksheet: ExcelJS.Worksheet, warnings: string[]): Sheet {
    const rowCount = Math.max(DEFAULT_ROW_LEN, worksheet.rowCount || 0);
    const columns = worksheet.columns ?? [];
    let colCount = Math.max(DEFAULT_COL_LEN, columns.length);
    const sheet = new Sheet(worksheet.name || "Sheet1", rowCount, colCount);
    sheet.visibility = worksheet.state;
    sheet.pageLayout = readExcelPageLayout(excel, worksheet);
    sheet.viewZoom = normalizeSheetZoom(worksheet.views?.[0]?.zoomScale);
    sheet.viewMode = normalizeSheetViewMode(worksheet.views?.[0]?.style);
    const styles: CellStyle[] = [];
    const styleIndices = new Map<string, number>();
    const plainStyles = new WeakMap<object, number>();
    const textStyles = new WeakMap<object, number>();
    let cachedArrays: CellRange[] = [];
    const styledColumns = columns.flatMap((column, index) =>
      column.style && Object.keys(column.style).length ? [index + 1] : []);

    const readRow = (row: ExcelJS.Row): void => {
      const ri = row.number - 1;
      if (cachedArrays.length && cachedArrays.some((range) => range.eri < ri)) {
        cachedArrays = cachedArrays.filter((range) => range.eri >= ri);
      }
      colCount = Math.max(colCount, row.cellCount);
      if (row.hidden) sheet.rows.setHidden(ri, true);
      if (row.height) {
        sheet.rows.setHeight(ri, Math.round(row.height * PT_TO_PX));
      }
      const readCell = (excelCell: ExcelJS.Cell, colNumber: number): void => {
        const ci = colNumber - 1;
        const value = excelCell.value;
        if (value && typeof value === "object" && "formula" in value &&
          isSpillFormula(`=${value.formula}`) && "shareType" in value && value.shareType === "array" &&
          "ref" in value && typeof value.ref === "string") cachedArrays.push(CellRange.valueOf(value.ref));
        const cached = cachedArrays.length > 0
          && cachedArrays.some((range) => range.includes(ri, ci) && (ri !== range.sri || ci !== range.sci));
        const text = !cached && isExcelTextCell(value);
        const native = excelCell.style;
        const styled = native.font || native.alignment || native.border || native.fill || native.numFmt || native.protection;
        let styleIndex = -1;
        if (styled || text) {
          const source = styled ? native : UNSTYLED;
          const cache = text ? textStyles : plainStyles;
          const cached = cache.get(source);
          if (cached !== undefined) {
            styleIndex = cached;
          } else {
            const converted = convertStyle(source);
            const style = text ? preserveExcelTextStyle(converted) : converted;
            if (style) {
              const key = JSON.stringify(normalizeStyle(style));
              styleIndex = styleIndices.get(key) ?? (styles.push(style) - 1);
              styleIndices.set(key, styleIndex);
            }
            cache.set(source, styleIndex);
          }
        }
        if (value == null && styleIndex < 0) return;
        const cell = cached ? {} : convertCell(excelCell, value);
        if (cell.cachedFormula && !warnings.includes(CACHE_WARNING)) warnings.push(CACHE_WARNING);
        if (styleIndex >= 0) cell.style = styleIndex;
        if (cell.text || cell.style !== undefined || cell.hyperlink) {
          sheet.rows.setCell(ri, ci, cell);
        }
      };
      const { _cells: cells, style } = row as SparseRow;
      if (!Array.isArray(cells) || (style && Object.keys(style).length)) {
        row.eachCell({ includeEmpty: true }, readCell);
      } else {
        cells.forEach((cell, index) => {
          if (cell) readCell(cell, index + 1);
        });
        for (const number of styledColumns) {
          if (number > row.cellCount) break;
          if (!cells[number - 1]) readCell(row.getCell(number), number);
        }
      }
    };
    const rows = (worksheet as SparseWorksheet)._rows;
    if (Array.isArray(rows)) {
      rows.forEach((row) => { if (row) readRow(row); });
    } else {
      worksheet.eachRow({ includeEmpty: true }, readRow);
    }

    sheet.styles = styles;
    sheet.cols.len = colCount;
    applyColumns(columns, sheet);
    applyMerges(worksheet, sheet);
    readExcelImages(excel, worksheet, sheet);
    readHomeStyles(worksheet, sheet);
    if (sheet.conditionalRules.some((rule) => rule.kind === "native" || (rule.kind === "expression"
      && !canRecalculate("=" + rule.first))) && !warnings.includes(FORMAT_WARNING)) warnings.push(FORMAT_WARNING);
    const filterRef = readAutoFilterRef(worksheet) ?? sheet.styledTables.find((table) => table.header)?.ref;
    if (filterRef) {
      sheet.autoFilter.setData({ ref: filterRef, filters: [], sort: null });
      sheet.alignAutoFilterHeader();
      sheet.refreshFilterView();
    }
    applyFreeze(worksheet, sheet);
    return sheet;
  }
}

const FORMAT_WARNING = "部分条件格式仅保留规则，在线预览可能与 Excel 不同。";
const CACHE_WARNING = "部分公式暂不支持重算，已保留 Excel 缓存值。修改源数据后，这些值及其关联结果可能过期。";

function canRecalculate(formula: string): boolean {
  try {
    return supportedExpression(new Parser(new Lexer(formula.slice(1)).tokenize()).parse());
  } catch {
    // Excel accepts syntax outside the local parser, e.g. structured references.
    return false;
  }
}

function convertCell(excelCell: ExcelJS.Cell, value: ExcelJS.CellValue): Cell {
  const cell: Cell = {};
  const formula = excelCell.formula;
  if (formula) {
    cell.text = formula.startsWith("=") ? formula : `=${formula}`;
    const result = excelCell.result;
    if (typeof result === "number" || typeof result === "boolean" || typeof result === "string") {
      storeFormulaValue(cell, result);
    } else if (result && "error" in result && typeof result.error === "string") {
      storeFormulaValue(cell, { error: result.error });
    } else {
      cell.value = valueToText(result);
    }
    if (result != null && !canRecalculate(cell.text)) cell.cachedFormula = cell.text;
    return cell;
  }
  if (typeof value === "number" && Number.isFinite(value)) {
    cell.text = formatPlainNumber(value);
    cell.value = value;
    return cell;
  }
  if (typeof value === "boolean") storeFormulaValue(cell, value);
  if (value && typeof value === "object" && "error" in value && typeof value.error === "string") {
    storeFormulaValue(cell, { error: value.error });
  }
  cell.text = valueToText(value);
  if (excelCell.type === ExcelJS.ValueType.Hyperlink) cell.hyperlink = excelCell.hyperlink;
  return cell;
}

function valueToText(value: ExcelJS.CellValue): string | undefined {
  if (value === null || value === undefined) {
    return undefined;
  }
  if (typeof value === "number") {
    return formatPlainNumber(value);
  }
  if (typeof value === "string" || typeof value === "boolean") {
    return String(value);
  }
  if (value instanceof Date) {
    return formatDate(value);
  }
  if (typeof value === "object") {
    if ("richText" in value && Array.isArray(value.richText)) {
      return value.richText.map((part) => part.text).join("");
    }
    if ("text" in value && typeof value.text === "string") {
      return value.text;
    }
    if ("result" in value && value.result !== undefined && value.result !== null) {
      return valueToText(value.result as ExcelJS.CellValue);
    }
    if ("error" in value && value.error) {
      return String(value.error);
    }
  }
  return String(value);
}

function isExcelTextCell(value: ExcelJS.CellValue): boolean {
  if (typeof value === "string") {
    return true;
  }
  return !!value && typeof value === "object" && "richText" in value && Array.isArray(value.richText);
}

function preserveExcelTextStyle(style: CellStyle | undefined): CellStyle {
  if (style?.numFmt && !isGeneralFormat(style.numFmt) && !isTextFormat(style.numFmt)) {
    return style;
  }
  return { ...style, numFmt: "@" };
}

function convertStyle(source: Partial<ExcelJS.Style>): CellStyle | undefined {
  const style: CellStyle = {};
  if (source.protection?.locked === false) style.locked = false;
  if (source.protection?.hidden === true) style.hidden = true;
  const font = source.font;
  if (font) {
    style.font = {
      name: font.name,
      size: font.size,
      bold: !!font.bold,
      italic: !!font.italic,
    };
    if (font.color) {
      style.color = excelColorToCss(font.color as ExcelColor, "#0a0a0a");
    }
    if (font.underline) {
      style.underline = font.underline === "double" || font.underline === "doubleAccounting" ? "double" : true;
    }
    if (font.strike) {
      style.strike = true;
    }
  }
  const align = source.alignment;
  if (align) {
    style.align = mapAlign(align.horizontal);
    style.indent = align.indent || undefined;
    style.rotation = align.textRotation || undefined;
    style.valign = mapVAlign(align.vertical);
    if (align.wrapText) {
      style.textwrap = true;
    }
  }
  const border = convertBorder(source.border);
  if (border) {
    style.border = border;
  }
  const fill = source.fill;
  if (fill && fill.type === "pattern") {
    const pattern = fill as ExcelJS.FillPattern;
    const fg = pattern.fgColor as ExcelColor | undefined;
    const bg = pattern.bgColor as ExcelColor | undefined;
    if (fg || bg) {
      style.bgcolor = excelColorToCss(fg ?? bg, "#ffffff");
    }
  }
  const numFmt = source.numFmt?.trim();
  if (numFmt && !/^general$/i.test(numFmt)) {
    style.numFmt = numFmt;
  }
  return isEmptyStyle(style) ? undefined : style;
}

function convertBorder(border: Partial<ExcelJS.Borders> | undefined): BorderStyle | undefined {
  if (!border) {
    return undefined;
  }
  const out: BorderStyle = {};
  (["top", "right", "bottom", "left"] as const).forEach((side) => {
    const item = border[side];
    if (!item?.style) {
      return;
    }
    out[side] = [item.style, excelColorToCss(item.color as ExcelColor | undefined, "#000000")];
  });
  const diagonal = border.diagonal;
  if (diagonal?.style && (diagonal.up || diagonal.down)) {
    out.diagonal = {
      up: diagonal.up, down: diagonal.down,
      stroke: [diagonal.style, excelColorToCss(diagonal.color as ExcelColor | undefined, "#000000")],
    };
  }
  return Object.keys(out).length ? out : undefined;
}

function applyColumns(columns: Partial<ExcelJS.Column>[], sheet: Sheet): void {
  columns.forEach((column, index) => {
    if (column.hidden) sheet.cols.setHidden(index, true);
    const width = column.width;
    if (width) {
      sheet.cols.setWidth(index, Math.max(1, Math.round(width * COL_CHAR_PX)));
    }
  });
}

function applyMerges(worksheet: ExcelJS.Worksheet, sheet: Sheet): void {
  const storage = (worksheet as SparseWorksheet)._merges;
  const merges = storage
    ? Object.values(storage).map(({ range }) => range)
    : (worksheet.model as { merges?: string[] }).merges ?? [];
  for (const ref of merges) {
    const range = CellRange.valueOf(ref);
    if (range.multiple()) {
      sheet.merge(range);
    }
  }
}

function mapAlign(value: ExcelJS.Alignment["horizontal"] | undefined): Align | undefined {
  if (value === "left" || value === "center" || value === "right") {
    return value;
  }
  return undefined;
}

function mapVAlign(value: ExcelJS.Alignment["vertical"] | undefined): VAlign | undefined {
  if (value === "top" || value === "middle" || value === "bottom") {
    return value;
  }
  return undefined;
}

function isEmptyStyle(style: CellStyle): boolean {
  return !style.font && !style.align && !style.valign && !style.bgcolor && !style.color
    && !style.textwrap && !style.indent && !style.rotation && !style.strike && !style.underline
    && !style.border && !style.numFmt && style.locked !== false && !style.hidden;
}

function formatDate(date: Date): string {
  const y = date.getFullYear();
  const m = String(date.getMonth() + 1).padStart(2, "0");
  const d = String(date.getDate()).padStart(2, "0");
  return `${y}-${m}-${d}`;
}

function applyFreeze(worksheet: ExcelJS.Worksheet, sheet: Sheet): void {
  const view = worksheet.views?.find((item) => item.state === "frozen");
  if (!view || view.state !== "frozen") {
    return;
  }
  sheet.setFreeze(view.ySplit ?? 0, view.xSplit ?? 0);
}

function readAutoFilterRef(worksheet: ExcelJS.Worksheet): string | undefined {
  const filter = worksheet.autoFilter;
  if (!filter) {
    return undefined;
  }
  if (typeof filter === "string") {
    return filter;
  }
  const from = typeof filter.from === "string" ? filter.from : xy2expr(filter.from.column - 1, filter.from.row - 1);
  const to = typeof filter.to === "string" ? filter.to : xy2expr(filter.to.column - 1, filter.to.row - 1);
  return `${from}:${to}`;
}
