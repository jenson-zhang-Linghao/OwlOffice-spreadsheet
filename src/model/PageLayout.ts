import { indexAt, stringAt } from "../shared/alphabet";
import { CellRange } from "./CellRange";
import { parseHomeRange, shiftStyledRanges } from "./HomeStyles";

export const PAPERS = [
  { id: "A3", inches: [11.69, 16.54], excel: 8 },
  { id: "A4", inches: [8.27, 11.69], excel: 9 },
  { id: "A5", inches: [5.83, 8.27], excel: 11 },
  { id: "B4", inches: [10.12, 14.33], excel: 12 },
  { id: "B5", inches: [7.17, 10.12], excel: 13 },
  { id: "Letter", inches: [8.5, 11], excel: 1 },
  { id: "Legal", inches: [8.5, 14], excel: 5 },
] as const;
export type PaperName = typeof PAPERS[number]["id"];
export type Orientation = "portrait" | "landscape";
export type PageAxis = "row" | "column";
export type RepeatBand = [number, number];

export interface PageMargins {
  top: number;
  right: number;
  bottom: number;
  left: number;
}

export const MARGIN_PRESETS = [
  { id: "normal", label: "普通", margins: { top: 30, right: 30, bottom: 30, left: 30 } },
  { id: "narrow", label: "窄", margins: { top: 19, right: 19, bottom: 19, left: 19 } },
  { id: "wide", label: "宽", margins: { top: 72, right: 96, bottom: 72, left: 96 } },
] as const;

export const PAGE_PALETTES = [
  { id: "office", label: "标准", colors: ["#4472c4", "#ed7d31", "#a5a5a5", "#ffc000", "#5b9bd5", "#70ad47"] },
  { id: "forest", label: "森林", colors: ["#28765d", "#507d33", "#40a083", "#c2a349", "#3d91a3", "#855638"] },
  { id: "ocean", label: "海蓝", colors: ["#255c91", "#357fa4", "#5ea7b9", "#1c5970", "#8b9cce", "#d49259"] },
  { id: "iris", label: "鸢尾", colors: ["#705397", "#ac659e", "#5771a9", "#9d5479", "#d78c8d", "#5c8589"] },
] as const;
export type PagePalette = typeof PAGE_PALETTES[number]["id"];

export const PAGE_FONTS = ["Arial", "Aptos", "等线", "微软雅黑", "宋体", "Georgia"] as const;
export const PAGE_THEMES = [
  { label: "标准", palette: "office", font: "Arial" },
  { label: "森林", palette: "forest", font: "等线" },
  { label: "海蓝", palette: "ocean", font: "Aptos" },
  { label: "鸢尾", palette: "iris", font: "微软雅黑" },
] as const;

export interface PageLayout {
  paper: PaperName;
  orientation: Orientation;
  margins: PageMargins;
  scale: number;
  fitWidth: number;
  fitHeight: number;
  printAreas: string[];
  rowBreaks: number[];
  columnBreaks: number[];
  repeatRows?: RepeatBand;
  repeatColumns?: RepeatBand;
  showGridLines: boolean;
  showHeadings: boolean;
  printGridLines: boolean;
  printHeadings: boolean;
  palette: PagePalette;
  font: string;
  background?: string;
}

export type PageLayoutPatch = Partial<PageLayout>;

export function createPageLayout(): PageLayout {
  return {
    paper: "A4", orientation: "landscape", margins: { ...MARGIN_PRESETS[0].margins },
    scale: 1, fitWidth: 0, fitHeight: 0, printAreas: [], rowBreaks: [], columnBreaks: [],
    showGridLines: true, showHeadings: true, printGridLines: false, printHeadings: false,
    palette: "office", font: "Arial",
  };
}

export function paperPixels(paper: PaperName, orientation: Orientation): [number, number] {
  const [w, h] = PAPERS.find(({ id }) => id === paper)!.inches;
  const dims: [number, number] = [Math.round(w * 96), Math.round(h * 96)];
  return orientation === "landscape" ? [dims[1], dims[0]] : dims;
}

export function marginPreset(layout: PageLayout): string {
  return MARGIN_PRESETS.find(({ margins }) => (
    margins.top === layout.margins.top && margins.right === layout.margins.right
    && margins.bottom === layout.margins.bottom && margins.left === layout.margins.left
  ))?.id ?? "custom";
}

export function parsePrintArea(value: string): CellRange | undefined {
  return parseHomeRange(value.trim().replaceAll("$", ""));
}

export function parseRepeatBand(value: string, axis: PageAxis): RepeatBand | undefined {
  const raw = value.trim().toUpperCase().replaceAll("$", "");
  const pattern = axis === "row" ? /^([1-9]\d{0,6})(?::([1-9]\d{0,6}))?$/ : /^([A-Z]{1,3})(?::([A-Z]{1,3}))?$/;
  const pieces = pattern.exec(raw);
  if (!pieces) return undefined;
  const index = (part: string) => axis === "row" ? Number(part) - 1 : indexAt(part);
  const start = index(pieces[1]);
  const end = index(pieces[2] ?? pieces[1]);
  return readBand([start, end], axis === "row" ? 1048576 : 16384);
}

export function formatRepeatBand(band: RepeatBand | undefined, axis: PageAxis): string {
  if (!band) return "";
  const text = (index: number) => axis === "row" ? String(index + 1) : stringAt(index);
  return `${text(band[0])}:${text(band[1])}`;
}

export function readPageLayout(value: unknown): PageLayout {
  const base = createPageLayout();
  if (!value || typeof value !== "object") return base;
  const raw = value as Record<string, unknown>;
  const paper = PAPERS.find((entry) => entry.id === raw.paper)?.id ?? base.paper;
  const orientation = raw.orientation === "portrait" ? "portrait" : "landscape";
  const margins = readMargins(raw.margins, paper, orientation);
  const areas = Array.isArray(raw.printAreas)
    ? [...new Set(raw.printAreas.flatMap((item) => typeof item === "string" ? parsePrintArea(item)?.toString() ?? [] : []))]
    : [];
  return {
    paper, orientation, margins,
    scale: clampNumber(raw.scale, 0.1, 4, 1),
    fitWidth: integer(raw.fitWidth, 0, 99),
    fitHeight: integer(raw.fitHeight, 0, 99),
    printAreas: areas,
    rowBreaks: readBreaks(raw.rowBreaks, 1048576),
    columnBreaks: readBreaks(raw.columnBreaks, 16384),
    repeatRows: readBand(raw.repeatRows, 1048576),
    repeatColumns: readBand(raw.repeatColumns, 16384),
    showGridLines: raw.showGridLines !== false,
    showHeadings: raw.showHeadings !== false,
    printGridLines: raw.printGridLines === true,
    printHeadings: raw.printHeadings === true,
    palette: PAGE_PALETTES.find(({ id }) => id === raw.palette)?.id ?? base.palette,
    font: typeof raw.font === "string" && raw.font.trim() ? raw.font.trim().slice(0, 100) : base.font,
    background: typeof raw.background === "string" && /^data:image\/(?:png|jpe?g|gif);base64,/i.test(raw.background)
      ? raw.background : undefined,
  };
}

export function shiftPageLayout(layout: PageLayout, axis: PageAxis, index: number, count: number): PageLayout {
  const row = axis === "row";
  const band = row ? layout.repeatRows : layout.repeatColumns;
  const source = band && (row ? new CellRange(band[0], 0, band[1], 0) : new CellRange(0, band[0], 0, band[1]));
  const moved = source && shiftStyledRanges([{ ref: source.toString() }], axis, index, count)[0];
  const range = moved && CellRange.valueOf(moved.ref);
  const newBand: RepeatBand | undefined = range && (row ? [range.sri, range.eri] : [range.sci, range.eci]);
  const breaks = (row ? layout.rowBreaks : layout.columnBreaks).map((at) =>
    at < index ? at : Math.max(index, at + count));
  return readPageLayout({
    ...layout,
    printAreas: shiftStyledRanges(layout.printAreas.map((ref) => ({ ref })), axis, index, count).map(({ ref }) => ref),
    ...(row ? { repeatRows: newBand, rowBreaks: breaks } : { repeatColumns: newBand, columnBreaks: breaks }),
  });
}

function readMargins(value: unknown, paper: PaperName, orientation: Orientation): PageMargins {
  const raw = value && typeof value === "object" ? value as Record<string, unknown> : {};
  const [width, height] = paperPixels(paper, orientation);
  const fit = (first: unknown, second: unknown, extent: number): [number, number] => {
    const a = clampNumber(first, 0, extent, 30);
    const b = clampNumber(second, 0, extent, 30);
    const ratio = a + b > extent - 48 ? (extent - 48) / (a + b) : 1;
    return [Math.round(a * ratio), Math.round(b * ratio)];
  };
  const [left, right] = fit(raw.left, raw.right, width);
  const [top, bottom] = fit(raw.top, raw.bottom, height);
  return { left, right, top, bottom };
}

function readBreaks(value: unknown, limit: number): number[] {
  if (!Array.isArray(value)) return [];
  return [...new Set(value.filter((item) => Number.isSafeInteger(item) && item > 0 && item < limit))].sort((a, b) => a - b);
}

function readBand(value: unknown, limit: number): RepeatBand | undefined {
  if (!Array.isArray(value) || value.length !== 2
    || !value.every((item) => Number.isSafeInteger(item) && item >= 0 && item < limit)) return undefined;
  return [Math.min(value[0], value[1]), Math.max(value[0], value[1])];
}

function clampNumber(value: unknown, min: number, max: number, fallback: number): number {
  return typeof value === "number" && Number.isFinite(value) ? Math.max(min, Math.min(max, value)) : fallback;
}

function integer(value: unknown, min: number, max: number): number {
  return Math.round(clampNumber(value, min, max, min));
}
