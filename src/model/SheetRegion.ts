import type { Cell } from "./Cell";
import type { CellRange } from "./CellRange";
import type { Sheet } from "./Sheet";

export function hasValue(cell: Cell | undefined): boolean {
  return !!cell?.text || (cell?.value !== undefined && cell.value !== "");
}

export function currentRegion(sheet: Sheet, seed: CellRange): CellRange {
  const range = seed.clone();
  if (!hasValue(sheet.getCell(range.sri, range.sci))) return range;
  const hasRow = (ri: number) => {
    for (let ci = range.sci; ci <= range.eci; ci += 1) if (hasValue(sheet.getCell(ri, ci))) return true;
    return false;
  };
  const hasColumn = (ci: number) => {
    for (let ri = range.sri; ri <= range.eri; ri += 1) if (hasValue(sheet.getCell(ri, ci))) return true;
    return false;
  };
  while (true) {
    const before = range.toString();
    while (range.sri > 0 && hasRow(range.sri - 1)) range.sri -= 1;
    while (range.eri + 1 < sheet.rows.len && hasRow(range.eri + 1)) range.eri += 1;
    while (range.sci > 0 && hasColumn(range.sci - 1)) range.sci -= 1;
    while (range.eci + 1 < sheet.cols.len && hasColumn(range.eci + 1)) range.eci += 1;
    if (range.toString() === before) return range;
  }
}
