import { CellRange } from "../model/CellRange";
import { parsePrintArea, type RepeatBand } from "../model/PageLayout";
import type { Sheet } from "../model/Sheet";
import { MAX_PRINT_PAGES, type PrintSetup } from "./PrintSetup";
import type { PrintAxisItem, PrintPage } from "./PrintPage";

type PageArea = { range: CellRange; rows: PrintAxisItem[]; columns: PrintAxisItem[] };

export function paginateSheet(sheet: Sheet, setup: PrintSetup): PrintPage[] {
  const { layout } = setup;
  const rows = axisItems(sheet.eachViewRow(), (index) => sheet.rows.getHeight(index));
  const cols = axisItems(Array.from({ length: sheet.cols.len }, (_, index) => index), (index) => sheet.cols.getWidth(index));
  const titleRows = repeated(rows, layout.repeatRows);
  const titleColumns = repeated(cols, layout.repeatColumns);
  const selected = layout.printAreas.flatMap((ref) => {
    const range = parsePrintArea(ref);
    return range && range.sri < sheet.rows.len && range.sci < sheet.cols.len ? [range] : [];
  });
  const areas = (selected.length ? selected : [sheet.usedRange() ?? CellRange.cell(0, 0)]).map((range) => ({
    range,
    rows: rows.filter(({ index }) => index >= range.sri && index <= range.eri && !inside(index, layout.repeatRows)),
    columns: cols.filter(({ index }) => index >= range.sci && index <= range.eci && !inside(index, layout.repeatColumns)),
  }));
  const fit = layout.fitWidth > 0 || layout.fitHeight > 0;
  const scale = fit ? fitScale(areas, setup, titleRows, titleColumns) : setup.scale;
  const rowBreaks = new Set(fit ? [] : layout.rowBreaks);
  const columnBreaks = new Set(fit ? [] : layout.columnBreaks);
  const capacityX = Math.max(1, setup.contentWidth / scale - setup.headingWidth - extent(titleColumns));
  const capacityY = Math.max(1, setup.contentHeight / scale - setup.headingHeight - extent(titleRows));
  const pages: PrintPage[] = [];
  for (const area of areas) {
    const horizontal = splitAxis(area.columns, capacityX, columnBreaks);
    const vertical = splitAxis(area.rows, capacityY, rowBreaks);
    for (const columns of horizontal) {
      for (const rows of vertical) {
        pages.push({
          sri: rows[0]?.index ?? titleRows[0]?.index ?? area.range.sri,
          sci: columns[0]?.index ?? titleColumns[0]?.index ?? area.range.sci,
          eri: rows.at(-1)?.index ?? titleRows.at(-1)?.index ?? area.range.eri,
          eci: columns.at(-1)?.index ?? titleColumns.at(-1)?.index ?? area.range.eci,
          scrollX: columns[0]?.offset ?? 0,
          scrollY: rows[0]?.offset ?? 0,
          scale, rows, columns, titleRows, titleColumns,
        });
        if (pages.length >= MAX_PRINT_PAGES) return pages;
      }
    }
  }
  return pages;
}

export function columnBands(
  sheet: Sheet,
  sci: number,
  eci: number,
  maxWidth: number,
): Array<{ sci: number; eci: number }> {
  if (sci > eci) return [];
  const indexes = Array.from({ length: eci - sci + 1 }, (_, offset) => sci + offset);
  const items = axisItems(indexes, (index) => sheet.cols.getWidth(index));
  return splitAxis(items, maxWidth, new Set()).map((band) => ({ sci: band[0].index, eci: band.at(-1)!.index }));
}

function axisItems(indexes: Iterable<number>, sizeAt: (index: number) => number): PrintAxisItem[] {
  let offset = 0;
  const items: PrintAxisItem[] = [];
  for (const index of indexes) {
    const size = sizeAt(index);
    items.push({ index, offset, size });
    offset += size;
  }
  return items;
}

function inside(index: number, band?: RepeatBand): boolean {
  return !!band && index >= band[0] && index <= band[1];
}

function repeated(items: PrintAxisItem[], band?: RepeatBand): PrintAxisItem[] {
  return band ? items.filter(({ index }) => inside(index, band)) : [];
}

function extent(items: PrintAxisItem[]): number {
  return items.reduce((sum, { size }) => sum + size, 0);
}

function splitAxis(items: PrintAxisItem[], capacity: number, breaks: Set<number>): PrintAxisItem[][] {
  const pieces: PrintAxisItem[][] = [];
  let start = 0;
  let total = 0;
  items.forEach((item, index) => {
    if (index > start && (breaks.has(item.index) || total + item.size > capacity + 0.001)) {
      pieces.push(items.slice(start, index));
      start = index;
      total = 0;
    }
    total += item.size;
  });
  pieces.push(items.slice(start));
  return pieces;
}

function fitScale(areas: PageArea[], setup: PrintSetup, titleRows: PrintAxisItem[], titleColumns: PrintAxisItem[]): number {
  const { fitWidth, fitHeight } = setup.layout;
  const prefixWidth = setup.headingWidth + extent(titleColumns);
  const prefixHeight = setup.headingHeight + extent(titleRows);
  const fits = (scale: number) => areas.every((area) =>
    (!fitWidth || fitsInBands(area.columns, setup.contentWidth / scale - prefixWidth, fitWidth))
    && (!fitHeight || fitsInBands(area.rows, setup.contentHeight / scale - prefixHeight, fitHeight)));
  if (fits(1)) return 1;
  let low = 0;
  let high = 1;
  for (let index = 0; index < 24; index += 1) {
    const mid = (low + high) / 2;
    if (fits(mid)) low = mid;
    else high = mid;
  }
  return Math.max(0.000001, low);
}

function fitsInBands(items: PrintAxisItem[], available: number, limit: number): boolean {
  if (available < 0) return false;
  let bands = 1;
  let used = 0;
  for (const { size } of items) {
    if (size > available + 0.001) return false;
    if (used > 0 && used + size > available + 0.001) {
      bands += 1;
      if (bands > limit) return false;
      used = 0;
    }
    used += size;
  }
  return true;
}
