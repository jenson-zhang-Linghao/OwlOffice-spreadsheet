import type { Sheet } from "../model/Sheet";

export class CellNavigator {
  static hasContent(sheet: Sheet, ri: number, ci: number): boolean {
    const text = sheet.getCell(ri, ci)?.text;
    return text !== undefined && text !== "";
  }

  static lastUsed(sheet: Sheet): { ri: number; ci: number } {
    let ri = 0;
    let ci = 0;
    sheet.rows.each((rowIndex, row) => {
      if (!row.cells) {
        return;
      }
      for (const key of Object.keys(row.cells)) {
        const col = Number(key);
        const cell = row.cells[col];
        if (cell?.text) {
          ri = Math.max(ri, rowIndex);
          ci = Math.max(ci, col);
        }
      }
    });
    return { ri, ci };
  }

  static lastUsedInRow(sheet: Sheet, ri: number): number {
    const row = sheet.rows.get(ri);
    if (!row?.cells) {
      return 0;
    }
    let ci = 0;
    for (const key of Object.keys(row.cells)) {
      const col = Number(key);
      if (row.cells[col]?.text) {
        ci = Math.max(ci, col);
      }
    }
    return ci;
  }

  static step(sheet: Sheet, ri: number, ci: number, dri: number, dci: number): { ri: number; ci: number } {
    const merge = sheet.merges.getFirstIncludes(ri, ci);
    let nextRi = ri + dri;
    let nextCi = ci + dci;
    if (merge) {
      if (dri > 0) {
        nextRi = Math.max(nextRi, merge.eri + 1);
      } else if (dri < 0) {
        nextRi = Math.min(nextRi, merge.sri - 1);
      }
      if (dci > 0) {
        nextCi = Math.max(nextCi, merge.eci + 1);
      } else if (dci < 0) {
        nextCi = Math.min(nextCi, merge.sci - 1);
      }
    }
    const row = clamp(nextRi, 0, sheet.rows.len - 1);
    const col = clamp(nextCi, 0, sheet.cols.len - 1);
    return {
      ri: dri === 0 ? ri : sheet.visibleDimension("row", row, dri < 0 ? -1 : 1) ??
        sheet.visibleDimension("row", row, dri < 0 ? 1 : -1) ?? ri,
      ci: dci === 0 ? ci : sheet.visibleDimension("column", col, dci < 0 ? -1 : 1) ??
        sheet.visibleDimension("column", col, dci < 0 ? 1 : -1) ?? ci,
    };
  }

  static edge(sheet: Sheet, ri: number, ci: number, dri: number, dci: number): { ri: number; ci: number } {
    const first = CellNavigator.step(sheet, ri, ci, dri, dci);
    if (first.ri === ri && first.ci === ci) return origin(sheet, ri, ci);
    const throughData = CellNavigator.hasContent(sheet, ri, ci) && CellNavigator.hasContent(sheet, first.ri, first.ci);
    let current = first;
    while (true) {
      const hasData = CellNavigator.hasContent(sheet, current.ri, current.ci);
      if (hasData && !throughData) return origin(sheet, current.ri, current.ci);
      const next = CellNavigator.step(sheet, current.ri, current.ci, dri, dci);
      if ((next.ri === current.ri && next.ci === current.ci) ||
        (throughData && !CellNavigator.hasContent(sheet, next.ri, next.ci))) {
        return origin(sheet, current.ri, current.ci);
      }
      current = next;
    }
  }
}

function origin(sheet: Sheet, ri: number, ci: number): { ri: number; ci: number } {
  return sheet.mergeOrigin(ri, ci);
}

function clamp(value: number, min: number, max: number): number {
  return Math.max(min, Math.min(max, value));
}
