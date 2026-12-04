import type { FormulaRef } from "../formula/formulaRefs";
import { formulaColor } from "../formula/formulaRefs";
import { cellDisplay, cellEditText, cellNoteText } from "../model/Cell";
import { dropdownBox, isSwitchOn, switchBox } from "../model/CellControl";
import { cellMarkBadgeReserve } from "../model/CellMarks";
import { CellRange } from "../model/CellRange";
import { DEFAULT_STYLE, type CellStyle } from "../model/CellStyle";
import { displayStyleForSheet } from "../model/HomeStyles";
import { cellIsFormula } from "../model/InputParse";
import type { Sheet } from "../model/Sheet";
import type { Selection } from "../selection/Selection";
import {
  CLIPBOARD_DASH,
  GRID_COLOR,
  HEADER_ACTIVE_BG,
  HEADER_BG,
  HEADER_BORDER,
  HEADER_HEIGHT,
  HEADER_TEXT,
  INDEX_WIDTH,
  BADGE_EDIT,
  NOTE_MARKER,
  SELECTION_FILL,
  SELECTION_STROKE,
} from "../shared/constants";
import type { Draw } from "./Draw";
import { paintFreezeLines, paintPanes, paneContentOrigin, type PaintPane } from "./FreezePane";
import { handleBox } from "../selection/ImageHitTester";
import { fillHandleBox } from "../selection/FillHandle";
import type { ImageHandle } from "../model/SheetImage";
import { ImagePainter } from "./ImagePainter";
import { paintCellBorders } from "./BorderStroke";
import { paintableBorder } from "./MergeBorder";
import { hidesHGrid, hidesVGrid } from "./MergeGrid";
import { paintCellText } from "./paintCellText";
import { imageCache } from "./image/ImageCache";

export class SheetPainter {
  private readonly images = new ImagePainter();

  paint(
    draw: Draw,
    sheet: Sheet,
    selection: Selection,
    scrollX: number,
    scrollY: number,
    selectedImageId?: number,
    clipboard?: CellRange,
    formulaRefs?: FormulaRef[],
    fillPreview?: CellRange,
    showFillHandle = true,
    showEditables = false,
  ): void {
    const { cssWidth: w, cssHeight: h } = draw;
    draw.clear();
    draw.fillRect(0, 0, w, h, "#ffffff");
    const viewW = w - INDEX_WIDTH;
    const viewH = h - HEADER_HEIGHT;
    const panes = paintPanes(sheet, scrollX, scrollY, viewW, viewH);
    const layout = sheet.pageLayout;
    if (layout.showHeadings) this.paintHeaders(draw, sheet, selection, scrollX, scrollY, w, h);
    const image = imageCache.ensure(layout.background);
    const background = image && draw.ctx.createPattern(image, "repeat");
    const rowBreaks = layout.rowBreaks.map((ri) => sheet.rowTop(ri));
    const columnBreaks = layout.columnBreaks.map((ci) => sheet.colLeft(ci));
    for (const pane of panes) {
      const origin = paneContentOrigin(pane);
      if (background) {
        draw.save();
        draw.translate(pane.clipX - origin.x, pane.clipY - origin.y);
        draw.ctx.fillStyle = background;
        draw.ctx.fillRect(origin.x, origin.y, pane.clipW, pane.clipH);
        draw.restore();
      }
      const visible = sheet.visibleRange(origin.x, origin.y, pane.clipW, pane.clipH);
      const rows = sheet.visibleRowsInView(origin.y, pane.clipH);
      if (layout.showGridLines) this.paintGrid(draw, sheet, visible, rows, pane);
      this.paintCells(draw, sheet, visible, rows, pane);
      this.paintCellMarks(draw, sheet, visible, rows, pane);
      if (showEditables) {
        this.paintEditables(draw, sheet, visible, rows, pane);
      }
      if (rowBreaks.length || columnBreaks.length) this.paintPageBreaks(draw, pane, rowBreaks, columnBreaks);
    }
    for (const pane of panes) {
      this.images.paint(draw, sheet, pane.scrollX, pane.scrollY, selectedImageId, pane);
    }
    if (selectedImageId === undefined) {
      for (const pane of panes) {
        this.paintSelection(draw, sheet, selection, pane, clipboard);
      }
      if (fillPreview) {
        for (const pane of panes) {
          this.paintClipboard(draw, sheet, fillPreview, pane);
        }
      }
    }
    if (formulaRefs?.length) {
      for (const pane of panes) {
        this.paintFormulaRefs(draw, sheet, formulaRefs, pane);
      }
    }
    if (clipboard) {
      for (const pane of panes) {
        this.paintClipboard(draw, sheet, clipboard, pane);
      }
    }
    for (const pane of panes) {
      this.paintFilterButtons(draw, sheet, pane);
    }
    paintFreezeLines(draw, sheet, w, h);
    if (selectedImageId === undefined) {
      this.paintFillHandle(draw, sheet, selection, scrollX, scrollY, showFillHandle);
    }
  }

  private paintPageBreaks(draw: Draw, pane: PaintPane, rows: number[], columns: number[]): void {
    const { ctx } = draw;
    const { clipX, clipY, clipW, clipH } = pane;
    const right = clipX + clipW;
    const bottom = clipY + clipH;
    draw.save();
    draw.clipRect(clipX, clipY, clipW, clipH);
    ctx.beginPath();
    for (const top of rows) {
      const y = HEADER_HEIGHT + top - pane.scrollY + 0.5;
      if (y < clipY || y >= bottom) continue;
      ctx.moveTo(clipX, y);
      ctx.lineTo(right, y);
    }
    for (const left of columns) {
      const x = INDEX_WIDTH + left - pane.scrollX + 0.5;
      if (x < clipX || x >= right) continue;
      ctx.moveTo(x, clipY);
      ctx.lineTo(x, bottom);
    }
    ctx.strokeStyle = "#5079a8";
    ctx.lineWidth = 1;
    ctx.setLineDash([4, 4]);
    ctx.stroke();
    draw.restore();
  }

  private paintGrid(
    draw: Draw,
    sheet: Sheet,
    visible: CellRange,
    rows: Array<{ ri: number; top: number; height: number }>,
    pane: PaintPane,
  ): void {
    draw.save();
    draw.clipRect(pane.clipX, pane.clipY, pane.clipW, pane.clipH);
    for (const row of rows) {
      const y = HEADER_HEIGHT + row.top - pane.scrollY;
      paintHGrid(draw, sheet, visible, row.ri, y, pane.scrollX, "top");
      paintHGrid(draw, sheet, visible, row.ri, y + row.height, pane.scrollX, "bottom");
    }
    for (let ci = visible.sci; ci <= visible.eci + 1 && ci <= sheet.cols.len; ci += 1) {
      const x = INDEX_WIDTH + sheet.colLeft(ci) - pane.scrollX;
      paintVGrid(draw, sheet, rows, ci, x, pane.scrollY);
    }
    draw.restore();
  }

  private paintCells(
    draw: Draw,
    sheet: Sheet,
    visible: CellRange,
    rows: Array<{ ri: number; top: number; height: number }>,
    pane: PaintPane,
  ): void {
    draw.save();
    draw.clipRect(pane.clipX - 1, pane.clipY - 1, pane.clipW + 2, pane.clipH + 2);
    const painted = new Set<string>();
    const displayStyle = displayStyleForSheet(sheet);
    const cells: Array<{ ri: number; ci: number; x: number; y: number; width: number; height: number; style: CellStyle }> = [];
    for (const row of rows) {
      for (const ci of sheet.eachViewColumn(visible.sci, visible.eci)) {
        const origin = sheet.mergeOrigin(row.ri, ci);
        const key = `${origin.ri},${origin.ci}`;
        if (painted.has(key)) {
          continue;
        }
        painted.add(key);
        const box = sheet.cellBox(origin.ri, origin.ci);
        const x = INDEX_WIDTH + box.x - pane.scrollX;
        const y = HEADER_HEIGHT + sheet.rowTop(origin.ri) - pane.scrollY;
        if (x > pane.clipX + pane.clipW || y > pane.clipY + pane.clipH
          || x + box.width < pane.clipX || y + box.height < pane.clipY) {
          continue;
        }
        const cell = sheet.getCell(origin.ri, origin.ci);
        const style = displayStyle(origin.ri, origin.ci);
        const explicitFill = cell?.style !== undefined && sheet.styles[cell.style]?.bgcolor;
        const fill = style.bgcolor && (explicitFill || style.bgcolor !== DEFAULT_STYLE.bgcolor) ? style.bgcolor : undefined;
        if (fill) {
          draw.fillRect(x, y, box.width + 1, box.height + 1, fill);
        } else if (sheet.merges.getFirstIncludes(origin.ri, origin.ci)?.multiple()) {
          draw.fillRect(x + 1, y + 1, Math.max(0, box.width - 2), Math.max(0, box.height - 2), "#ffffff");
        }
        cells.push({ ...origin, x, y, width: box.width, height: box.height, style });
      }
    }
    for (const { ri, ci, x, y, width, height, style } of cells) {
      const cell = sheet.getCell(ri, ci);
      paintCellBorders(draw, x, y, width, height, paintableBorder(sheet, ri, ci));
      const control = sheet.getCellControlKind(ri, ci);
      if (control === "switch") {
        const track = switchBox(width, height);
        draw.switchControl(x + track.x, y + track.y, track.width, track.height, isSwitchOn(cellEditText(cell, style)));
      } else {
        const showFormula = sheet.showFormulas && cellIsFormula(cell, style) && !sheet.isCellContentHidden(ri, ci);
        const text = showFormula ? cell?.text : cellDisplay(cell, style);
        if (text) {
          const markReserve = cellMarkBadgeReserve(width, height, sheet.displayCellMark(ri, ci));
          const dropdownReserve = control === "dropdown" ? dropdownBox(width, height).width : 0;
          const textWidth = Math.max(0, width - Math.max(markReserve, dropdownReserve));
          const textStyle = cell?.hyperlink ? { ...style, underline: true, color: style.color === DEFAULT_STYLE.color ? "#0563c1" : style.color } : style;
          paintCellText(draw, text, x, y, textWidth, height, textStyle, showFormula ? "left" : sheet.cellAlign(ri, ci));
        }
        if (control === "dropdown") {
          draw.cellDropdown(x, y, width, height);
        }
      }
      if (cell?.comment) draw.noteMarker(x, y, width, height, cell.comment.resolved ? "#87739b" : "#7841aa");
      else if (cellNoteText(cell)) draw.noteMarker(x, y, width, height, NOTE_MARKER);
    }
    draw.restore();
  }

  private paintEditables(
    draw: Draw,
    sheet: Sheet,
    visible: CellRange,
    rows: Array<{ ri: number; top: number; height: number }>,
    pane: PaintPane,
  ): void {
    draw.save();
    draw.clipRect(pane.clipX, pane.clipY, pane.clipW, pane.clipH);
    for (const row of rows) {
      const y = HEADER_HEIGHT + row.top - pane.scrollY;
      for (const ci of sheet.eachViewColumn(visible.sci, visible.eci)) {
        if (!sheet.hasEditable(row.ri, ci) || sheet.getCellControl(row.ri, ci)) continue;
        const x = INDEX_WIDTH + sheet.colLeft(ci) - pane.scrollX;
        const width = sheet.cols.visibleWidth(ci);
        if (x > pane.clipX + pane.clipW || x + width < pane.clipX) continue;
        draw.editBadge(x, y, width, row.height, BADGE_EDIT);
      }
    }
    draw.restore();
  }

  private paintFormulaRefs(draw: Draw, sheet: Sheet, refs: FormulaRef[], pane: PaintPane): void {
    draw.save();
    draw.clipRect(pane.clipX, pane.clipY, pane.clipW, pane.clipH);
    const handles: ImageHandle[] = ["nw", "n", "ne", "e", "se", "s", "sw", "w"];
    for (const ref of refs) {
      const box = rangeScreenBox(sheet, ref.range, pane);
      if (box.width <= 0 || box.height <= 0) {
        continue;
      }
      const color = formulaColor(ref.colorIndex);
      draw.fillRect(box.x, box.y, box.width, box.height, color.fill);
      draw.strokeRect(box.x, box.y, box.width, box.height, color.stroke, 2);
      for (const handle of handles) {
        const item = handleBox(box, handle);
        draw.fillRect(item.x, item.y, item.size, item.size, "#ffffff");
        draw.strokeRect(item.x, item.y, item.size, item.size, color.stroke, 1);
      }
    }
    draw.restore();
  }

  private paintCellMarks(
    draw: Draw,
    sheet: Sheet,
    visible: CellRange,
    rows: Array<{ ri: number; top: number; height: number }>,
    pane: PaintPane,
  ): void {
    draw.save();
    draw.clipRect(pane.clipX, pane.clipY, pane.clipW, pane.clipH);
    const painted = new Set<string>();
    for (const row of rows) {
      for (const ci of sheet.eachViewColumn(visible.sci, visible.eci)) {
        const origin = sheet.mergeOrigin(row.ri, ci);
        const key = `${origin.ri},${origin.ci}`;
        if (painted.has(key)) {
          continue;
        }
        painted.add(key);
        const mark = sheet.displayCellMark(origin.ri, origin.ci);
        if (!mark) {
          continue;
        }
        const box = sheet.cellBox(origin.ri, origin.ci);
        const x = INDEX_WIDTH + box.x - pane.scrollX;
        const y = HEADER_HEIGHT + sheet.rowTop(origin.ri) - pane.scrollY;
        if (x > pane.clipX + pane.clipW || y > pane.clipY + pane.clipH
          || x + box.width < pane.clipX || y + box.height < pane.clipY) {
          continue;
        }
        draw.cellMarkBadges(x, y, box.width, box.height, mark);
      }
    }
    draw.restore();
  }

  private paintSelection(
    draw: Draw,
    sheet: Sheet,
    selection: Selection,
    pane: PaintPane,
    clipboard?: CellRange,
  ): void {
    draw.save();
    draw.clipRect(pane.clipX, pane.clipY, pane.clipW, pane.clipH);
    for (const range of selection.ranges()) {
      const box = rangeScreenBox(sheet, range, pane);
      if (box.width <= 0 || box.height <= 0) {
        continue;
      }
      draw.fillRect(box.x, box.y, box.width, box.height, SELECTION_FILL);
      if (!sameRange(range, clipboard)) {
        draw.strokeRect(box.x, box.y, box.width, box.height, SELECTION_STROKE, 2);
      }
    }
    draw.restore();
  }

  private paintFillHandle(
    draw: Draw,
    sheet: Sheet,
    selection: Selection,
    scrollX: number,
    scrollY: number,
    show: boolean,
  ): void {
    if (!show) {
      return;
    }
    const box = fillHandleBox(sheet, selection.range, scrollX, scrollY);
    draw.fillRect(box.x, box.y, box.size, box.size, "#ffffff");
    draw.strokeRect(box.x, box.y, box.size, box.size, SELECTION_STROKE, 1);
  }

  private paintClipboard(
    draw: Draw,
    sheet: Sheet,
    range: CellRange,
    pane: PaintPane,
  ): void {
    const box = rangeScreenBox(sheet, range, pane);
    draw.save();
    draw.clipRect(pane.clipX, pane.clipY, pane.clipW, pane.clipH);
    draw.strokeRect(box.x, box.y, box.width, box.height, SELECTION_STROKE, 2, CLIPBOARD_DASH);
    draw.restore();
  }

  private paintHeaders(
    draw: Draw,
    sheet: Sheet,
    selection: Selection,
    scrollX: number,
    scrollY: number,
    w: number,
    h: number,
  ): void {
    const viewW = w - INDEX_WIDTH;
    const viewH = h - HEADER_HEIGHT;
    const fsw = sheet.freezeTotalWidth();
    const fsh = sheet.freezeTotalHeight();
    const [fri, fci] = sheet.freeze;
    draw.fillRect(0, 0, w, HEADER_HEIGHT, HEADER_BG);
    draw.fillRect(0, 0, INDEX_WIDTH, h, HEADER_BG);
    draw.line(0, HEADER_HEIGHT, w, HEADER_HEIGHT, HEADER_BORDER);
    draw.line(INDEX_WIDTH, 0, INDEX_WIDTH, h, HEADER_BORDER);
    draw.setFont("12px Arial");
    if (fci > 0) {
      draw.save();
      draw.clipRect(INDEX_WIDTH, 0, fsw, HEADER_HEIGHT);
      paintColHeaders(draw, sheet, selection, 0, fci - 1, 0);
      draw.restore();
    }
    draw.save();
    draw.clipRect(INDEX_WIDTH + fsw, 0, Math.max(0, viewW - fsw), HEADER_HEIGHT);
    const startCol = sheet.findColAt(scrollX + fsw);
    const endCol = sheet.findColAt(scrollX + viewW) ?? { ci: sheet.cols.len - 1 };
    paintColHeaders(draw, sheet, selection, startCol?.ci ?? fci, endCol.ci, scrollX);
    draw.restore();
    if (fri > 0) {
      draw.save();
      draw.clipRect(0, HEADER_HEIGHT, INDEX_WIDTH, fsh);
      paintRowHeaders(draw, sheet, selection, sheet.visibleRowsInView(0, fsh), 0);
      draw.restore();
    }
    draw.save();
    draw.clipRect(0, HEADER_HEIGHT + fsh, INDEX_WIDTH, Math.max(0, viewH - fsh));
    paintRowHeaders(draw, sheet, selection, sheet.visibleRowsInView(scrollY + fsh, viewH - fsh), scrollY);
    draw.restore();
    draw.fillRect(0, 0, INDEX_WIDTH, HEADER_HEIGHT, HEADER_BG);
    draw.strokeRect(0, 0, INDEX_WIDTH, HEADER_HEIGHT, HEADER_BORDER);
  }

  private paintFilterButtons(draw: Draw, sheet: Sheet, pane: PaintPane): void {
    if (!sheet.autoFilter.active()) {
      return;
    }
    const header = sheet.autoFilter.hrange();
    if (sheet.isRowHidden(header.sri)) return;
    draw.save();
    draw.clipRect(pane.clipX, pane.clipY, pane.clipW, pane.clipH);
    for (const ci of sheet.eachViewColumn(header.sci, header.eci)) {
      const box = sheet.filterHeaderBox(header.sri, ci);
      const x = INDEX_WIDTH + box.x - pane.scrollX;
      const y = HEADER_HEIGHT + box.y - pane.scrollY;
      if (x > pane.clipX + pane.clipW || y > pane.clipY + pane.clipH
        || x + box.width < pane.clipX || y + box.height < pane.clipY) {
        continue;
      }
      const marked = !!sheet.autoFilter.getSort(ci) || !!sheet.autoFilter.getFilter(ci);
      draw.dropdown(x, y, box.width, box.height, marked);
    }
    draw.restore();
  }
}

function paintColHeaders(
  draw: Draw,
  sheet: Sheet,
  selection: Selection,
  sci: number,
  eci: number,
  scrollX: number,
): void {
  for (const ci of sheet.eachViewColumn(sci, eci)) {
    const x = INDEX_WIDTH + sheet.colLeft(ci) - scrollX;
    const width = sheet.cols.visibleWidth(ci);
    const active = selection.coversCol(ci);
    if (active) {
      draw.fillRect(x, 0, width, HEADER_HEIGHT, HEADER_ACTIVE_BG);
    }
    draw.line(x + width, 0, x + width, HEADER_HEIGHT, HEADER_BORDER);
    if (sheet.cols.isHidden(ci - 1)) draw.line(x + 2, 0, x + 2, HEADER_HEIGHT, HEADER_TEXT);
    if (sheet.cols.isHidden(ci + 1) && sheet.visibleDimension("column", ci + 1, 1) === undefined) {
      draw.line(x + width - 2, 0, x + width - 2, HEADER_HEIGHT, HEADER_TEXT);
    }
    draw.fillText(colLabel(ci), x + width / 2, HEADER_HEIGHT / 2, HEADER_TEXT, "center", "middle");
  }
}

function paintRowHeaders(
  draw: Draw,
  sheet: Sheet,
  selection: Selection,
  rows: Array<{ ri: number; top: number; height: number }>,
  scrollY: number,
): void {
  for (const row of rows) {
    const y = HEADER_HEIGHT + row.top - scrollY;
    const active = selection.coversRow(row.ri);
    if (active) {
      draw.fillRect(0, y, INDEX_WIDTH, row.height, HEADER_ACTIVE_BG);
    }
    draw.line(0, y + row.height, INDEX_WIDTH, y + row.height, HEADER_BORDER);
    if (sheet.rows.isHidden(row.ri - 1)) draw.line(0, y + 2, INDEX_WIDTH, y + 2, HEADER_TEXT);
    if (sheet.rows.isHidden(row.ri + 1) && sheet.visibleDimension("row", row.ri + 1, 1) === undefined) {
      draw.line(0, y + row.height - 2, INDEX_WIDTH, y + row.height - 2, HEADER_TEXT);
    }
    draw.fillText(String(row.ri + 1), INDEX_WIDTH / 2, y + row.height / 2, HEADER_TEXT, "center", "middle");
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
    const x = INDEX_WIDTH + sheet.colLeft(ci) - scrollX;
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
  rows: Array<{ ri: number; top: number; height: number }>,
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
    const y = HEADER_HEIGHT + row.top - scrollY;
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

function colLabel(ci: number): string {
  let n = ci + 1;
  let text = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    text = String.fromCharCode(65 + rem) + text;
    n = Math.floor((n - 1) / 26);
  }
  return text;
}

function sameRange(a: CellRange, b?: CellRange): boolean {
  return !!b && a.sri === b.sri && a.sci === b.sci && a.eri === b.eri && a.eci === b.eci;
}

export function rangeScreenBox(
  sheet: Sheet,
  range: CellRange,
  pane: PaintPane,
): { x: number; y: number; width: number; height: number } {
  const x = INDEX_WIDTH + sheet.colLeft(range.sci) - pane.scrollX;
  const y = HEADER_HEIGHT + sheet.rowTop(range.sri) - pane.scrollY;
  let width = 0;
  let height = 0;
  for (let ci = range.sci; ci <= range.eci; ci += 1) {
    width += sheet.cols.visibleWidth(ci);
  }
  for (let ri = range.sri; ri <= range.eri; ri += 1) {
    if (!sheet.isRowHidden(ri)) {
      height += sheet.rows.getHeight(ri);
    }
  }
  return { x, y, width, height };
}

