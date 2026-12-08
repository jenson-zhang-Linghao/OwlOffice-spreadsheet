import { t } from "../../i18n/locale";
import { cellNoteText } from "../../model/Cell";
import type { Sheet } from "../../model/Sheet";
import { cellScreenXY, paintPanes, paneContentOrigin } from "../../render/FreezePane";
import { HEADER_HEIGHT, INDEX_WIDTH } from "../../shared/constants";
import { xy2expr } from "../../shared/alphabet";

type Note = { ri: number; ci: number; text: string };
type Visibility = { all: boolean; exceptions: Set<string> };

export class NoteLayer {
  private readonly el = document.createElement("div");
  private readonly visibility = new WeakMap<Sheet, Visibility>();
  private preview?: { sheet: Sheet; ri: number; ci: number };
  private cached?: { sheet: Sheet; revision: number; notes: Note[] };

  constructor(host: HTMLElement) {
    this.el.className = "ho-sheet-note-layer";
    host.append(this.el);
  }

  notes(sheet: Sheet, revision: number): Note[] {
    if (this.cached?.sheet === sheet && this.cached.revision === revision) return this.cached.notes;
    const notes: Note[] = [];
    sheet.rows.each((ri, row) => {
      for (const [key, cell] of Object.entries(row.cells ?? {})) {
        const text = cellNoteText(cell);
        if (text) notes.push({ ri, ci: Number(key), text });
      }
    });
    notes.sort((a, b) => a.ri - b.ri || a.ci - b.ci);
    this.cached = { sheet, revision, notes };
    const exceptions = this.visibility.get(sheet)?.exceptions;
    if (exceptions?.size) {
      const keys = new Set(notes.map(({ ri, ci }) => xy2expr(ci, ri)));
      for (const key of exceptions) if (!keys.has(key)) exceptions.delete(key);
    }
    return notes;
  }

  showingAll(sheet: Sheet): boolean {
    return this.visibility.get(sheet)?.all ?? false;
  }

  toggleAll(sheet: Sheet): void {
    this.visibility.set(sheet, { all: !this.showingAll(sheet), exceptions: new Set() });
  }

  showing(sheet: Sheet, ri: number, ci: number): boolean {
    const state = this.visibility.get(sheet);
    return !!state && state.all !== state.exceptions.has(xy2expr(ci, ri));
  }

  toggleOne(sheet: Sheet, ri: number, ci: number): void {
    const state = this.visibility.get(sheet) ?? { all: false, exceptions: new Set<string>() };
    const key = xy2expr(ci, ri);
    if (state.exceptions.has(key)) state.exceptions.delete(key);
    else state.exceptions.add(key);
    this.visibility.set(sheet, state);
  }

  previewNote(sheet: Sheet, ri: number, ci: number): void {
    this.preview = { sheet, ri, ci };
  }

  clearPreview(): void {
    this.preview = undefined;
  }

  render(sheet: Sheet, revision: number, scroll: HTMLElement, ri: number, ci: number): void {
    if (this.preview && (this.preview.sheet !== sheet || this.preview.ri !== ri || this.preview.ci !== ci)) {
      this.clearPreview();
    }
    const state = this.visibility.get(sheet);
    if (!this.preview && !state?.all && !state?.exceptions.size) {
      if (this.el.firstChild) this.el.replaceChildren();
      return;
    }
    const notes = this.notes(sheet, revision);
    const content = document.createDocumentFragment();
    const maxX = scroll.clientWidth;
    const maxY = scroll.clientHeight;
    const minX = INDEX_WIDTH;
    const minY = HEADER_HEIGHT;
    const frozenWidth = sheet.freezeTotalWidth();
    const frozenHeight = sheet.freezeTotalHeight();
    const visible = paintPanes(sheet, scroll.scrollLeft, scroll.scrollTop, maxX - minX, maxY - minY)
      .map((pane) => {
        const { x, y } = paneContentOrigin(pane);
        return sheet.visibleRange(x, y, pane.clipW, pane.clipH);
      });
    const width = Math.min(210, maxX - minX - 8);
    if (width > 0) {
      for (const { ri, ci, text } of notes) {
        const previewing = this.preview?.ri === ri && this.preview.ci === ci;
        if (!previewing && !this.showing(sheet, ri, ci)) continue;
        if (!visible.some((range) => range.includes(ri, ci)) || sheet.isRowHidden(ri) || sheet.cols.isHidden(ci)) continue;
        const box = sheet.cellBox(ri, ci);
        const { x, y } = cellScreenXY(sheet, box.x, box.y, scroll.scrollLeft, scroll.scrollTop);
        const clipX = minX + (ci >= sheet.freeze[1] ? frozenWidth : 0);
        const clipY = minY + (ri >= sheet.freeze[0] ? frozenHeight : 0);
        if (x + box.width <= clipX || y + box.height <= clipY || x >= maxX || y >= maxY) continue;
        const tip = document.createElement("div");
        tip.className = "ho-sheet-note-card";
        tip.setAttribute("aria-label", t("单元格 {0} 的注释", xy2expr(ci, ri)));
        tip.textContent = text;
        const toRight = x + box.width + 4;
        const preferred = toRight + width <= maxX ? toRight : x - width - 4;
        tip.style.width = `${width}px`;
        tip.style.left = `${Math.max(minX, preferred)}px`;
        tip.style.top = `${Math.max(clipY, y)}px`;
        tip.style.maxHeight = `${Math.min(160, maxY - Math.max(clipY, y))}px`;
        content.append(tip);
      }
    }
    this.el.replaceChildren(content);
  }

  destroy(): void {
    this.el.remove();
  }
}
