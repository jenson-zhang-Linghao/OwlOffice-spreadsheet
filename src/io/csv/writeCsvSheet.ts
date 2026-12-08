import type { Cell } from "../../model/Cell";
import { cellIsFormula } from "../../model/InputParse";
import type { Sheet } from "../../model/Sheet";

export function writeCsvSheet(sheet: Sheet): Blob {
  const records = new Map<number, Map<number, string>>();
  const addField = (ri: number, ci: number, cell: Cell) => {
    // Keep imported text such as IDs and formula-like literals as entered.
    const value = cellIsFormula(cell, sheet.rawStyle(ri, ci)) ? cell.value : cell.text ?? cell.value;
    if (value === undefined || value === "") return;
    const text = String(value);
    let row = records.get(ri);
    if (!row) {
      row = new Map();
      records.set(ri, row);
    }
    row.set(ci, /[,;"\t\r\n]/.test(text) ? `"${text.replaceAll('"', '""')}"` : text);
  };
  sheet.rows.each((ri, row) => {
    for (const [ci, cell] of Object.entries(row.cells ?? {})) addField(ri, Number(ci), cell);
  });
  for (const { ri, ci, cells } of sheet.spills.entries()) {
    cells.forEach((row, r) => row.forEach((cell, c) => {
      if (r || c) addField(ri + r, ci + c, cell);
    }));
  }

  // Emit only populated records and intervening gaps, independent of grid size.
  const parts = ["\uFEFF"];
  let nextRow = 0;
  for (const [ri, row] of [...records].sort(([a], [b]) => a - b)) {
    let lastCol = 0;
    const fields: string[] = ["\r\n".repeat(ri - nextRow)];
    for (const [ci, text] of [...row].sort(([a], [b]) => a - b)) {
      fields.push(",".repeat(ci - lastCol), text);
      lastCol = ci;
    }
    parts.push(fields.join("") + "\r\n");
    nextRow = ri + 1;
  }
  return new Blob(parts, { type: "text/csv;charset=utf-8" });
}
