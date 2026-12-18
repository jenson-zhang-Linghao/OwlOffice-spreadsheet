import { compareFilterValue } from "../model/AutoFilter";
import { cellDisplay, cloneCell, type Cell } from "../model/Cell";
import type { CellRange } from "../model/CellRange";
import { cellIsFormula } from "../model/InputParse";
import type { Sheet } from "../model/Sheet";
import { translateFormula } from "./fillSeries";
import type { CellReplacement } from "./ReplaceCellsCommand";

export function copyMovedCell(sheet: Sheet, srcRi: number, srcCi: number, ri: number, ci: number): Cell | undefined {
  const cell = cloneCell(sheet.getCell(srcRi, srcCi));
  if (cell?.text && cellIsFormula(cell, sheet.getCellStyle(srcRi, srcCi))) {
    const cached = cell.cachedFormula === cell.text;
    cell.text = translateFormula(cell.text, ri - srcRi, ci - srcCi, sheet.name);
    if (cached) cell.cachedFormula = cell.text;
    else delete cell.value;
  }
  return cell;
}

export type SortKey = { column: number; order: "asc" | "desc" };

export function sortedCellChanges(sheet: Sheet, range: CellRange, column: number, order: SortKey["order"]): CellReplacement[] {
  return sortByKeys(sheet, range, [{ column, order }]);
}

export function sortByKeys(sheet: Sheet, range: CellRange, keys: SortKey[]): CellReplacement[] {
  const rows = Array.from({ length: range.rowCount() }, (_, index) => {
    const ri = range.sri + index;
    const values = keys.map(({ column }) => {
      const cell = sheet.getCell(ri, column);
      return String(cell?.value ?? cellDisplay(cell, sheet.getCellStyle(ri, column)));
    });
    return { ri, values };
  });
  rows.sort((a, b) => {
    for (const [i, key] of keys.entries()) {
      const left = a.values[i], right = b.values[i];
      const order = !left || !right ? Number(!left) - Number(!right)
        : (key.order === "asc" ? 1 : -1) * compareFilterValue(left, right);
      if (order) return order;
    }
    return 0;
  });
  const changes: CellReplacement[] = [];
  range.each((ri, ci) => {
    const srcRi = rows[ri - range.sri].ri;
    if (srcRi !== ri) changes.push({ ri, ci, cell: copyMovedCell(sheet, srcRi, ci, ri, ci) });
  });
  return changes;
}
