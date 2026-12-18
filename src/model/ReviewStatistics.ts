import { cellNoteText } from "./Cell";
import { cellIsFormula } from "./InputParse";
import type { Sheet } from "./Sheet";
import type { Workbook } from "./Workbook";
import { xy2expr } from "../shared/alphabet";

function sheetStatistics(sheet: Sheet) {
  let cells = 0;
  let formulas = 0;
  let notes = 0;
  let comments = 0;
  let lastRow = 0;
  let lastColumn = 0;
  sheet.rows.each((ri, row) => {
    for (const [key, cell] of Object.entries(row.cells ?? {})) {
      const ci = Number(key);
      const hasData = !!cell.text || (cell.value !== undefined && cell.value !== "");
      const hasNote = !!cellNoteText(cell);
      if (hasData) cells += 1;
      if (cellIsFormula(cell, sheet.styles[cell.style ?? -1])) formulas += 1;
      if (hasNote) notes += 1;
      if (cell.comment) comments += 1;
      if (hasData || hasNote || cell.comment || cell.style !== undefined || cell.merge) {
        lastRow = Math.max(lastRow, ri);
        lastColumn = Math.max(lastColumn, ci);
      }
    }
  });
  sheet.merges.forEach(({ eri, eci }) => {
    lastRow = Math.max(lastRow, eri);
    lastColumn = Math.max(lastColumn, eci);
  });

  return {
    lastCell: xy2expr(lastColumn, lastRow),
    cells,
    formulas,
    notes,
    comments,
    tables: sheet.styledTables.length,
    charts: sheet.charts.length + sheet.xlsCharts.filter(chart => !chart.preview).length,
    images: sheet.images.size(),
  };
}

export function workbookStatistics(workbook: Workbook) {
  const active = workbook.active();
  const sheet = sheetStatistics(active);
  const book = { sheets: workbook.sheets.length, cells: 0, tables: 0, formulas: 0, charts: 0 };
  for (const entry of workbook.sheets) {
    const counted = entry === active ? sheet : sheetStatistics(entry);
    book.cells += counted.cells;
    book.tables += counted.tables;
    book.formulas += counted.formulas;
    book.charts += counted.charts;
  }
  return { sheet, book };
}
