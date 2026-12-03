import type { Sheet } from "../../model/Sheet";

// A native hidden row can represent a filter result, a manual hide, or both.
// Only overlapping rows need an explicit flag to round-trip that distinction.
const MANUAL_ROWS_URI = "{2C8437F1-8C33-4825-A56D-A0F56E61925C}";

export function manualHiddenOverlap(sheet: Sheet): number[] {
  return [...sheet.autoFilter.hiddenRows].filter((index) => sheet.rows.isHidden(index));
}

export function writeManualRowVisibility(xml: string, rows: readonly number[]): string {
  if (!rows.length) return xml;
  const ext = `<ext uri="${MANUAL_ROWS_URI}"><ho:manualHiddenRows xmlns:ho="urn:hump-office:spreadsheet">${rows.join(",")}</ho:manualHiddenRows></ext>`;
  const existing = /<\/extLst>(?=\s*<\/worksheet>)/;
  if (existing.test(xml)) return xml.replace(existing, `${ext}</extLst>`);
  const empty = /<extLst\s*\/>(?=\s*<\/worksheet>)/;
  if (empty.test(xml)) {
    return xml.replace(empty, `<extLst>${ext}</extLst>`);
  }
  return xml.replace("</worksheet>", `<extLst>${ext}</extLst></worksheet>`);
}

export function readManualRowVisibility(xml: string): Set<number> {
  return new Set((/<(?:[\w.-]+:)?manualHiddenRows\b[^>]*>([\d,]+)<\/(?:[\w.-]+:)?manualHiddenRows>/.exec(xml)?.[1] ?? "")
    .split(",").filter(Boolean).map(Number));
}

export function applyManualRowVisibility(sheet: Sheet, explicit: ReadonlySet<number>): void {
  for (const index of sheet.autoFilter.hiddenRows) {
    if (sheet.rows.isHidden(index) && !explicit.has(index)) sheet.rows.setHidden(index, false);
  }
}
