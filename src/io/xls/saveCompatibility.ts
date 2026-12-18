import { t } from "../../i18n/locale";
import type { Sheet } from "../../model/Sheet";
import type { Workbook } from "../../model/Workbook";
import { xy2expr } from "../../shared/alphabet";
import { RETAINED_CHART } from "./readDrawings";

export const UNKNOWN_FORMULA = "部分公式已保留原计算结果，无法重新计算";
export const CACHED_FORMULA = "部分公式暂不支持重算，已保留 Excel 缓存值。修改源数据后，这些值及其关联结果可能过期。";
export const REQUIRE_REFRESH = "原始公式已保留，部分结果可能过期，请用 Excel 重新计算。";

// Non-modelled records that have no sheet, cell, font, name or stream offsets.
// Retain only these standalone records when assembling a new worksheet stream.
export const PRINT_RECORDS = [0x14, 0x15, 0x83, 0x84] as const;

// Other BIFF records we consume, regenerate, or recognize as bookkeeping.
// Unknown IDs are reported only if we actually have to rebuild the stream.
const globals = new Set([
  0xe1,0xc1,0xe2,0x5c,0x42,0x161,0x1c0,0x13d,0x9c,0x1af,0x1bc,0x3d,0x40,0x8d,0x22,0xe,
  0x1b7,0xda,0x31,0x41e,0xe0,0x293,0x92,0x160,0x85,0x8c,0x1ae,0x17,0x1c1,0xeb,0xfc,0xff,
  0x863,0x18,0x5b,0x12,0x13,0x19,0xd3,0x3c,
]);
const worksheet = new Set([
  0x20b,0xd7,0xd,0xc,0xf,0x11,0x10,0x5f,0x80,0x225,0x81,0x2a,0x2b,0x82,...PRINT_RECORDS,
  0x26,0x27,0x28,0x29,0xa1,0x55,0x7d,0x200,0x208,0xfd,0xbd,0xec,0x5d,0x23e,0x1d,0x867,0xbe,
  0x201,0x204,0x203,0x205,0x207,6,0x27e,0xe5,0x1b2,0x1be,0x1b6,0x3c,0x1c,0x1b8,0x800,0x4bc,
  0x41,0x12,0x13,0x63,0xdd,0x1b0,0x9e,0xb0,0x1a,0x1b,
]);

export function trackRecord(ids: number[], id: number, global: boolean) {
  if (ids.length < 8 && !(global ? globals : worksheet).has(id) && !ids.includes(id)) ids.push(id);
}

export function rebuildWarnings(book: Workbook) {
  const warnings = new Set(book.importWarnings.filter(item =>
    item !== RETAINED_CHART && item !== CACHED_FORMULA && item !== UNKNOWN_FORMULA).map(item => t(item)));
  if (book.xlsSkippedIds.length) {
    const ids = book.xlsSkippedIds.map(id => "0x" + id.toString(16).padStart(4, "0"));
    warnings.add(t("重建 XLS 时无法保留未识别的记录（{0}）。", ids.join(", ")));
  }
  return warnings;
}

export function sheetWarnings(sheet: Sheet, warnings: Set<string>) {
  if (sheet.listCellControls().length) warnings.add(t("工作表“{0}”的单元格控件无法写入 XLS。", sheet.name));
  if (sheet.listCellMarks().length || sheet.listCheckmarks().length) warnings.add(t("工作表“{0}”的单元格标记无法写入 XLS。", sheet.name));
}

export function lostFormulaWarning(sheet: Sheet, count: number, locations: number[]): string {
  const examples = locations.map(key => xy2expr(key % 256, Math.floor(key / 256)));
  return t("工作表“{0}”有 {1} 个公式只能保存计算结果，原公式将丢失（{2}）。", sheet.name, count, examples.join(", "));
}
