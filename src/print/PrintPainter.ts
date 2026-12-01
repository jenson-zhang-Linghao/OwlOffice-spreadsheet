import { cellDisplay, cellNoteText } from "../model/Cell";
import { cellMarkBadgeReserve, isEmptyMark } from "../model/CellMarks";
import { CellRange } from "../model/CellRange";
import { DEFAULT_STYLE } from "../model/CellStyle";
import { displayStyleForSheet } from "../model/HomeStyles";
import { cellIsFormula } from "../model/InputParse";
import type { Sheet } from "../model/Sheet";
import { resolveChartData, type ChartSheetLookup } from "../model/SheetChart";
import { paintChart } from "../render/paintChart";
import { imageRect } from "../model/SheetImage";
import type { Draw } from "../render/Draw";
import { imageCache } from "../render/image/ImageCache";
import { paintCellBorders } from "../render/BorderStroke";
import { paintableBorder } from "../render/MergeBorder";
import { hidesHGrid, hidesVGrid } from "../render/MergeGrid";
import { paintCellText } from "../render/paintCellText";
import { GRID_COLOR, HEADER_HEIGHT, INDEX_WIDTH, NOTE_MARKER } from "../shared/constants";
import { stringAt } from "../shared/alphabet";
import type { PrintAxisItem, PrintPage } from "./PrintPage";
import type { PrintSetup } from "./PrintSetup";

type PrintWindow = { scrollX: number; scrollY: number; width: number; height: number };
type PrintRow = { ri: number; top: number; height: number };
type AxisSegment = { items: PrintAxisItem[]; start: number; size: number; title: boolean };

export class PrintPainter {
  constructor(private readonly findSheet?: ChartSheetLookup) {}

  paint(draw: Draw, sheet: Sheet, page: PrintPage, setup: PrintSetup): void {
    draw.clear();
    draw.fillRect(0, 0, setup.cssWidth, setup.cssHeight, "#ffffff");
    draw.save();
    draw.translate(setup.layout.margins.left, setup.layout.margins.top);
    draw.scale(page.scale, page.scale);
    draw.clipRect(0, 0, setup.contentWidth / page.scale, setup.contentHeight / page.scale);
    if (setup.layout.printHeadings) paintHeadings(draw, page, setup);
    draw.translate(setup.headingWidth, setup.headingHeight);

    const rows = segments(page.titleRows, page.rows);
    const columns = segments(page.titleColumns, page.columns);
    const displayStyle = displayStyleForSheet(sheet);
    for (const vertical of rows) {
      const viewRows = vertical.items.map(({ index, offset, size }) => ({ ri: index, top: offset, height: size }));
      for (const horizontal of columns) {
        const visible = new CellRange(
          viewRows[0].ri, horizontal.items[0].index, viewRows.at(-1)!.ri, horizontal.items.at(-1)!.index,
        );
        const window: PrintWindow = {
          scrollX: horizontal.items[0].offset, scrollY: vertical.items[0].offset,
          width: horizontal.size, height: vertical.size,
        };
        draw.save();
        draw.translate(horizontal.start, vertical.start);
        draw.clipRect(0, 0, window.width, window.height);
        if (setup.layout.printGridLines) paintGrid(draw, sheet, visible, viewRows, window);
        paintCells(draw, sheet, visible, viewRows, window, displayStyle);
        if (!vertical.title && !horizontal.title) paintObjects(draw, sheet, window, this.findSheet);
        draw.restore();
      }
    }
    draw.restore();
  }
}

function segments(titles: PrintAxisItem[], body: PrintAxisItem[]): AxisSegment[] {
  const result: AxisSegment[] = [];
  let start = 0;
  for (const [items, title] of [[titles, true], [body, false]] as const) {
    let segment: AxisSegment | undefined;
    let previous: PrintAxisItem | undefined;
    for (const item of items) {
      if (!segment || !previous || Math.abs(previous.offset + previous.size - item.offset) > 0.01) {
        segment = { items: [], start, size: 0, title };
        result.push(segment);
      }
      segment.items.push(item);
      segment.size += item.size;
      start += item.size;
      previous = item;
    }
  }
  return result;
}

function paintHeadings(draw: Draw, page: PrintPage, setup: PrintSetup): void {
  const width = setup.headingWidth;
  const height = setup.headingHeight;
  const background = "#f1f3f2";
  const color = "#4c5653";
  draw.setFont("11px Arial");
  let x = width;
  for (const col of [...page.titleColumns, ...page.columns]) {
    draw.fillRect(x, 0, col.size, height, background);
    draw.strokeRect(x, 0, col.size, height, GRID_COLOR);
    draw.fillText(stringAt(col.index), x + col.size / 2, height / 2, color, "center", "middle");
    x += col.size;
  }
  let y = height;
  for (const row of [...page.titleRows, ...page.rows]) {
    draw.fillRect(0, y, width, row.size, background);
    draw.strokeRect(0, y, width, row.size, GRID_COLOR);
    draw.fillText(String(row.index + 1), width / 2, y + row.size / 2, color, "center", "middle");
    y += row.size;
  }
  draw.fillRect(0, 0, width, height, background);
}

function paintGrid(
  draw: Draw,
  sheet: Sheet,
  visible: CellRange,
  rows: PrintRow[],
  page: PrintWindow,
): void {
  for (const row of rows) {
    const y = row.top - page.scrollY;
    paintHGrid(draw, sheet, visible, row.ri, y, page.scrollX, "top");
    paintHGrid(draw, sheet, visible, row.ri, y + row.height, page.scrollX, "bottom");
  }
  for (let ci = visible.sci; ci <= visible.eci + 1 && ci <= sheet.cols.len; ci += 1) {
    const x = sheet.colLeft(ci) - page.scrollX;
    paintVGrid(draw, sheet, rows, ci, x, page.scrollY);
  }
}

function paintHGrid(
  draw: Draw,
  sheet: Sheet,
  visible: CellRange,
  ri: number,
  y: number,
  scrollX: number,
  edge: "top" | "bottom",
): void {
  let start: number | undefined;
  let end = 0;
  const flush = (end: number): void => {
    if (start !== undefined && end > start) {
      draw.line(start, y, end, y, GRID_COLOR);
    }
    start = undefined;
  };
  for (const ci of sheet.eachViewColumn(visible.sci, visible.eci)) {
    const x = sheet.colLeft(ci) - scrollX;
    const width = sheet.cols.visibleWidth(ci);
    if (hidesHGrid(sheet, ri, ci, edge)) {
      flush(x);
    } else if (start === undefined) {
      start = x;
    }
    end = x + width;
  }
  flush(end);
}

function paintVGrid(
  draw: Draw,
  sheet: Sheet,
  rows: PrintRow[],
  boundaryCi: number,
  x: number,
  scrollY: number,
): void {
  let start: number | undefined;
  const flush = (end: number): void => {
    if (start !== undefined && end > start) {
      draw.line(x, start, x, end, GRID_COLOR);
    }
    start = undefined;
  };
  for (let i = 0; i < rows.length; i += 1) {
    const row = rows[i];
    const y = row.top - scrollY;
    if (hidesVGrid(sheet, row.ri, boundaryCi)) {
      flush(y);
    } else if (start === undefined) {
      start = y;
    }
    if (i === rows.length - 1) {
      flush(hidesVGrid(sheet, row.ri, boundaryCi) ? y : y + row.height);
    }
  }
}

function paintCells(
  draw: Draw,
  sheet: Sheet,
  visible: CellRange,
  rows: PrintRow[],
  page: PrintWindow,
  displayStyle: ReturnType<typeof displayStyleForSheet>,
): void {
  const painted = new Set<string>();
  for (const row of rows) {
    for (const ci of sheet.eachViewColumn(visible.sci, visible.eci)) {
      const origin = sheet.mergeOrigin(row.ri, ci);
      const key = `${origin.ri},${origin.ci}`;
      if (painted.has(key)) {
        continue;
      }
      painted.add(key);
      const box = sheet.cellBox(origin.ri, origin.ci);
      const x = box.x - page.scrollX;
      const y = (origin.ri === row.ri ? row.top : sheet.rowTop(origin.ri)) - page.scrollY;
      const cell = sheet.getCell(origin.ri, origin.ci);
      const style = displayStyle(origin.ri, origin.ci);
      const merge = sheet.merges.getFirstIncludes(origin.ri, origin.ci);
      const fill = style.bgcolor && style.bgcolor !== DEFAULT_STYLE.bgcolor
        ? style.bgcolor
        : merge?.multiple()
          ? "#ffffff"
          : undefined;
      if (fill) {
        draw.fillRect(x + 1, y + 1, Math.max(0, box.width - 2), Math.max(0, box.height - 2), fill);
      }
      paintCellBorders(draw, x, y, box.width, box.height, paintableBorder(sheet, origin.ri, origin.ci));
      const showFormula = sheet.showFormulas && cellIsFormula(cell, style);
      const text = showFormula ? cell?.text : cellDisplay(cell, style);
      if (text) {
        const markReserve = cellMarkBadgeReserve(box.width, box.height, sheet.displayCellMark(origin.ri, origin.ci));
        const textWidth = Math.max(0, box.width - markReserve);
        paintCellText(draw, text, x, y, textWidth, box.height, style, showFormula ? "left" : sheet.cellAlign(origin.ri, origin.ci));
      }
      if (cellNoteText(cell)) {
        draw.noteMarker(x, y, box.width, box.height, NOTE_MARKER);
      }
      const mark = sheet.displayCellMark(origin.ri, origin.ci);
      if (!isEmptyMark(mark) && mark) {
        draw.cellMarkBadges(x, y, box.width, box.height, mark);
      }
    }
  }
}

function paintObjects(draw: Draw, sheet: Sheet, page: PrintWindow, findSheet?: ChartSheetLookup): void {
  const intersects = (x: number, y: number, width: number, height: number) =>
    x < page.width && y < page.height && x + width > 0 && y + height > 0;
  for (const image of sheet.images.list()) {
    const rect = imageRect(image);
    const x = rect.x - INDEX_WIDTH - page.scrollX;
    const y = rect.y - HEADER_HEIGHT - page.scrollY;
    if (!intersects(x, y, rect.width, rect.height)) continue;
    const ready = imageCache.ensure(image.url);
    if (ready) draw.drawImage(ready, x, y, rect.width, rect.height);
  }
  for (const chart of sheet.charts) {
    const { x, y, width, height } = chart.bounds;
    const left = x - page.scrollX;
    const top = y - page.scrollY;
    if (!intersects(left, top, width, height)) continue;
    draw.save();
    draw.translate(left, top);
    paintChart(draw.ctx, chart, resolveChartData(sheet, chart, findSheet), width, height);
    draw.restore();
  }
}
