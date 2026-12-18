import { cellDisplay, cloneCell } from "../model/Cell";
import { CellRange } from "../model/CellRange";
import { hasValue } from "../model/SheetRegion";
import type { Sheet } from "../model/Sheet";
import type { CellReplacement } from "./ReplaceCellsCommand";
import { copyMovedCell } from "./sortCells";

export function uniqueRows(sheet: Sheet, range: CellRange, columns: number[]): number[] {
  const seen = new Set<string>();
  const keep: number[] = [];
  for (let ri = range.sri; ri <= range.eri; ri++) {
    const key = JSON.stringify(columns.map((ci) =>
      cellDisplay(sheet.getCell(ri, ci), sheet.getCellStyle(ri, ci)).toLowerCase()));
    if (seen.has(key)) continue;
    seen.add(key);
    keep.push(ri);
  }
  return keep;
}

// Compact only the chosen rectangle. Cells outside it stay in place.
export function compactRows(sheet: Sheet, range: CellRange, keep: number[]): CellReplacement[] {
  const changes: CellReplacement[] = [];
  for (let ri = range.sri; ri <= range.eri; ri++) {
    const source = keep[ri - range.sri];
    if (source === ri) continue;
    for (let ci = range.sci; ci <= range.eci; ci++) {
      const cell = source === undefined ? undefined : copyMovedCell(sheet, source, ci, ri, ci);
      if (cell || sheet.getCell(ri, ci)) changes.push({ ri, ci, cell });
    }
  }
  return changes;
}

export function splitFields(text: string, delimiter: string, merge: boolean): string[] {
  if (!delimiter) return [text];
  const fields: string[] = [];
  let value = "", quoted = false;
  for (let i = 0; i < text.length;) {
    if (!quoted && text.startsWith(delimiter, i)) {
      fields.push(value);
      value = "";
      i += delimiter.length;
      if (merge) while (text.startsWith(delimiter, i)) i += delimiter.length;
    } else if (text[i] === '"' && (quoted || !value)) {
      if (quoted && text[i + 1] === '"') {
        value += '"';
        i += 2;
      } else {
        quoted = !quoted;
        i++;
      }
    } else value += text[i++];
  }
  return quoted ? [text] : [...fields, value];
}

export function splitRows(sheet: Sheet, source: CellRange, delimiter: string, merge: boolean) {
  const rows: string[][] = [];
  let width = 1;
  for (let ri = source.sri; ri <= source.eri; ri++) {
    const text = cellDisplay(sheet.getCell(ri, source.sci), sheet.getCellStyle(ri, source.sci));
    const row = splitFields(text, delimiter, merge);
    width = Math.max(width, row.length);
    rows.push(row);
  }
  const range = new CellRange(source.sri, source.sci, source.eri, source.sci + width - 1);
  const overwrite = rows.some((_, i) => {
    const cells = sheet.rows.get(i + source.sri)?.cells;
    if (!cells || width === 1) return false;
    return Object.keys(cells).some((key) => {
      const ci = Number(key);
      return ci > source.sci && ci <= range.eci && hasValue(cells[ci]);
    });
  });
  return { rows, range, overwrite };
}

export function splitChanges(sheet: Sheet, range: CellRange, rows: string[][]): CellReplacement[] {
  const changes: CellReplacement[] = [];
  function write(ri: number, ci: number, text: string) {
    const old = sheet.getCell(ri, ci);
    if (!text && !hasValue(old)) return;
    const cell = cloneCell(old) ?? {};
    delete cell.value;
    delete cell.formulaResult;
    delete cell.cachedFormula;
    delete cell.xlsResultOnly;
    delete cell.hyperlink;
    delete cell.hyperlinkTooltip;
    cell.text = text;
    // Never interpret a field as a formula, or drop a leading zero from an ID.
    if (text) cell.style = sheet.addStyle({ ...sheet.rawStyle(ri, ci), numFmt: "@" });
    changes.push({ ri, ci, cell });
  }
  rows.forEach((fields, index) => {
    const ri = range.sri + index;
    fields.forEach((text, offset) => write(ri, range.sci + offset, text));
    // Clear populated trailing cells only, even when one row is much wider than the others.
    if (fields.length === range.colCount()) return;
    for (const key of Object.keys(sheet.rows.get(ri)?.cells ?? {})) {
      const ci = Number(key);
      if (ci >= range.sci + fields.length && ci <= range.eci) write(ri, ci, "");
    }
  });
  return changes;
}
