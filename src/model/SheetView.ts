export type SheetViewMode = "normal" | "pageBreakPreview" | "pageLayout";

export function normalizeSheetViewMode(value: unknown): SheetViewMode {
  return value === "pageBreakPreview" || value === "pageLayout" ? value : "normal";
}
