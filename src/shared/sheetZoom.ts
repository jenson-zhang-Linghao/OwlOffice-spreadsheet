export const MIN_SHEET_ZOOM = 10;
export const MAX_SHEET_ZOOM = 400;
export const DEFAULT_SHEET_ZOOM = 100;

export function normalizeSheetZoom(value: unknown): number {
  return typeof value === "number" && Number.isFinite(value)
    ? Math.max(MIN_SHEET_ZOOM, Math.min(MAX_SHEET_ZOOM, Math.round(value)))
    : DEFAULT_SHEET_ZOOM;
}
