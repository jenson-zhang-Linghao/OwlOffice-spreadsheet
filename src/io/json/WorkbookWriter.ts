import { cloneStyle } from "../../model/CellStyle";
import { readPageLayout } from "../../model/PageLayout";
import type { Sheet } from "../../model/Sheet";
import type { SheetJson, WorkbookJson } from "../../model/SheetJson";
import type { Workbook } from "../../model/Workbook";
import { xy2expr } from "../../shared/alphabet";
import { DEFAULT_SHEET_ZOOM } from "../../shared/sheetZoom";

export class WorkbookWriter {
  write(book: Workbook): WorkbookJson {
    const sheets = book.sheets.map((sheet) => this.writeSheet(sheet));
    if (sheets.length && Object.keys(book.protection).length) sheets[0].workbookProtection = { ...book.protection };
    if (sheets.length && Object.keys(book.fileSharing).length) sheets[0].fileSharing = { ...book.fileSharing };
    if (sheets.length && book.definedNames.length) sheets[0].definedNames = book.definedNames;
    return sheets;
  }

  writeSheet(sheet: Sheet, includeRows = true): SheetJson {
    return {
      name: sheet.name,
      visibility: sheet.visibility === "visible" ? undefined : sheet.visibility,
      sheetProtection: Object.keys(sheet.protection).length ? { ...sheet.protection } : undefined,
      table: sheet.table,
      filters: sheet.filters,
      styles: sheet.styles.map((style) => cloneStyle(style)),
      conditionalRules: sheet.conditionalRules.length ? sheet.conditionalRules.map((rule) => ({ ...rule })) : undefined,
      styledTables: sheet.styledTables.length ? sheet.styledTables.map((table) => ({ ...table })) : undefined,
      dataValidations: sheet.dataValidations.length ? sheet.dataValidations : undefined,
      merges: sheet.merges.getData(),
      cols: sheet.cols.getData(),
      rows: includeRows ? sheet.rows.getData() : { len: sheet.rows.len },
      uploadimages: sheet.images.getData(),
      pageLayout: readPageLayout(sheet.pageLayout),
      viewZoom: sheet.viewZoom !== DEFAULT_SHEET_ZOOM ? sheet.viewZoom : undefined,
      viewMode: sheet.viewMode !== "normal" ? sheet.viewMode : undefined,
      showFormulas: sheet.showFormulas || undefined,
      charts: sheet.charts.length ? sheet.charts.map((chart) => ({ ...chart, bounds: { ...chart.bounds } })) : undefined,
      autofilter: sheet.autoFilter.getData(),
      freeze: xy2expr(sheet.freeze[1], sheet.freeze[0]),
      checkmarks: sheet.listCheckmarks().map((item) => xy2expr(item.ci, item.ri)),
      editables: sheet.listEditableCells().map((item) => xy2expr(item.ci, item.ri)),
      cellControls: sheet.listCellControls().map((item) => ({
        ref: xy2expr(item.ci, item.ri),
        kind: item.control.kind,
        ...(item.control.kind === "dropdown" ? { options: item.control.options } : {}),
      })),
      cellMarks: sheet.listCellMarks().map((item) => ({
        ref: xy2expr(item.ci, item.ri),
        ...(item.mark.priority ? { priority: item.mark.priority } : {}),
        ...(item.mark.shape ? { shape: item.mark.shape } : {}),
        ...(item.mark.verdict ? { verdict: item.mark.verdict } : {}),
      })),
    };
  }
}
