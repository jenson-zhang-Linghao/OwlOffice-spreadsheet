import type { Cell } from "../../model/Cell";
import type { CellRange } from "../../model/CellRange";
import { isTextFormat } from "../../model/NumberFormat";
import type { Sheet } from "../../model/Sheet";

export type SelectionStats = {
  count: number;
  numericCount: number;
  sum: number;
  min: number;
  max: number;
};

export const SELECTION_METRICS = [
  { id: "average", label: "平均值", visible: true, value: (stats) => stats.numericCount ? stats.sum / stats.numericCount : undefined },
  { id: "count", label: "计数", visible: true, value: (stats) => stats.count || undefined },
  { id: "numericCount", label: "数字计数", visible: false, value: (stats) => stats.numericCount || undefined },
  { id: "min", label: "最小值", visible: false, value: (stats) => stats.numericCount ? stats.min : undefined },
  { id: "max", label: "最大值", visible: false, value: (stats) => stats.numericCount ? stats.max : undefined },
  { id: "sum", label: "求和", visible: true, value: (stats) => stats.numericCount ? stats.sum : undefined },
] satisfies Array<{ id: string; label: string; visible: boolean; value: (stats: SelectionStats) => number | undefined }>;

export function selectionStatsForRanges(sheet: Sheet, ranges: CellRange[]): SelectionStats {
  const stats: SelectionStats = { count: 0, numericCount: 0, sum: 0, min: Infinity, max: -Infinity };
  if (!ranges.length || (ranges.length === 1 && !ranges[0].multiple())) return stats;

  const addCell = (cell: Cell | undefined) => {
    if (!cell || (!cell.text && (cell.value === undefined || cell.value === ""))) return;
    stats.count += 1;
    if (cell.style !== undefined && isTextFormat(sheet.styles[cell.style]?.numFmt)) return;
    const value = typeof cell.value === "number"
      ? cell.value
      : cell.value === undefined && cell.text?.trim() && !cell.text.startsWith("=")
        ? Number(cell.text)
        : NaN;
    if (!Number.isFinite(value)) return;
    stats.numericCount += 1;
    stats.sum += value;
    stats.min = Math.min(stats.min, value);
    stats.max = Math.max(stats.max, value);
  };

  const first = ranges[0];
  if (ranges.length === 1 && first.rowCount() * first.colCount() <= 512) {
    first.each((ri, ci) => {
      if (!sheet.isRowHidden(ri)) addCell(sheet.getCell(ri, ci));
    });
    return stats;
  }
  sheet.rows.each((ri, row) => {
    if (!row.cells || sheet.isRowHidden(ri) || !ranges.some(({ sri, eri }) => ri >= sri && ri <= eri)) return;
    for (const [key, cell] of Object.entries(row.cells)) {
      const ci = Number(key);
      if (ranges.some((range) => range.includes(ri, ci))) addCell(cell);
    }
  });
  return stats;
}

export function formatStatNumber(value: number): string {
  if (!Number.isFinite(value)) return "—";
  if (value !== 0 && Math.abs(value) < 1e-8) return value.toExponential(5);
  return value.toLocaleString("zh-CN", { maximumFractionDigits: 8 });
}
