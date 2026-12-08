import { mountLocalized, t } from "../../i18n/locale";
import type { Sheet } from "../../model/Sheet";
import {
  CHART_TYPES,
  MAX_CHART_HEIGHT,
  MAX_CHART_WIDTH,
  MIN_CHART_HEIGHT,
  MIN_CHART_WIDTH,
  resolveChartData,
  type ChartData,
  type ChartSheetLookup,
  type SheetChart,
} from "../../model/SheetChart";
import type { ImageRect } from "../../model/SheetImage";
import { Draw } from "../../render/Draw";
import { cellScreenXY } from "../../render/FreezePane";
import { paintChart } from "../../render/paintChart";
import { HEADER_HEIGHT, INDEX_WIDTH } from "../../shared/constants";

type ChartCard = {
  frame: HTMLElement;
  draw: Draw;
  chart?: SheetChart;
  revision?: number;
  data?: ChartData;
};

type ChartDrag = {
  sheet: Sheet;
  chart: SheetChart;
  pointerId: number;
  mode: "move" | "resize";
  x: number;
  y: number;
  bounds: ImageRect;
  moved: boolean;
};

export class ChartLayer {
  private readonly element = document.createElement("div");
  private readonly cards = new Map<number, ChartCard>();
  private sheet?: Sheet;
  private selected?: number;
  private drag?: ChartDrag;
  private sx = 0;
  private sy = 0;
  private zoom = 1;

  constructor(
    host: HTMLElement,
    private readonly canEdit: () => boolean,
    private readonly edit: (chart: SheetChart) => void,
    private readonly remove: (chart: SheetChart) => void,
    private readonly move: (chart: SheetChart, bounds: ImageRect) => void,
    private readonly onSelectionChange: () => void,
    private readonly findSheet?: ChartSheetLookup,
  ) {
    this.element.className = "ho-sheet-chart-layer";
    mountLocalized(this.element, () => this.element.setAttribute("aria-label", t("工作表图表")));
    host.append(this.element);
  }

  selection(sheet: Sheet): SheetChart | undefined {
    return this.sheet === sheet ? sheet.charts.find((chart) => chart.id === this.selected) : undefined;
  }

  select(id?: number): void {
    if (this.selected === id) return;
    this.selected = id;
    this.markSelected();
    this.onSelectionChange();
  }

  focus(id: number): void {
    this.select(id);
    this.cards.get(id)?.frame.focus({ preventScroll: true });
  }

  render(sheet: Sheet, sx: number, sy: number, revision: number, formulaEditing: boolean, zoom: number): void {
    if (this.sheet !== sheet) {
      this.clear();
      this.sheet = sheet;
    }
    this.sx = sx;
    this.sy = sy;
    const zoomChanged = this.zoom !== zoom;
    this.zoom = zoom;
    this.element.classList.toggle("is-formula-editing", formulaEditing);
    const editable = this.canEdit();
    this.element.classList.toggle("is-editable", editable);
    const visibleIds = new Set(sheet.charts.map((chart) => chart.id));
    for (const [id, card] of this.cards) {
      if (visibleIds.has(id)) continue;
      card.frame.remove();
      this.cards.delete(id);
      if (this.selected === id) this.selected = undefined;
    }
    for (const chart of sheet.charts) {
      const card = this.cards.get(chart.id) ?? this.addCard(chart.id);
      const bounds = this.drag?.chart.id === chart.id ? this.drag.bounds : chart.bounds;
      const wasResized = card.draw.cssWidth !== bounds.width || card.draw.cssHeight !== bounds.height;
      const changed = card.chart !== chart || card.revision !== revision;
      this.position(sheet, card, bounds);
      if (changed) {
        card.chart = chart;
        card.revision = revision;
        card.data = resolveChartData(sheet, chart, this.findSheet);
        card.frame.setAttribute("aria-label", chart.title || t(CHART_TYPES.find((entry) => entry.id === chart.kind)!.label));
      }
      if (changed || wasResized || zoomChanged) this.repaint(card, chart, bounds, zoomChanged);
      for (const button of card.frame.querySelectorAll<HTMLButtonElement>("button")) button.disabled = !editable;
    }
    this.markSelected();
  }

  cancelDrag(): void {
    this.drag = undefined;
  }

  clear(): void {
    this.cancelDrag();
    this.selected = undefined;
    this.cards.clear();
    this.element.replaceChildren();
  }

  destroy(): void {
    this.clear();
    this.element.remove();
  }

  private addCard(id: number): ChartCard {
    const frame = document.createElement("section");
    frame.tabIndex = 0;
    frame.className = "ho-sheet-chart-card";
    mountLocalized(frame, () => {
      frame.innerHTML = `
        <canvas aria-hidden="true"></canvas>
        <div class="ho-sheet-chart-actions">
          <button type="button" data-chart-edit>${t("编辑图表")}</button>
          <button type="button" data-chart-remove aria-label="${t("删除图表")}" title="${t("删除图表")}">${t("删除")}</button>
        </div>
        <span class="ho-sheet-chart-resize" data-chart-resize title="${t("拖动调整图表大小")}" aria-hidden="true"></span>
      `;
    });
    const draw = new Draw(frame.querySelector("canvas")!);
    const card = { frame, draw };
    this.cards.set(id, card);
    this.element.append(frame);
    frame.addEventListener("focusin", () => this.select(id));
    frame.addEventListener("pointerdown", (event) => this.begin(event, id, frame));
    frame.addEventListener("pointermove", (event) => this.preview(event, card));
    frame.addEventListener("pointerup", (event) => this.finish(event, card, true));
    frame.addEventListener("pointercancel", (event) => this.finish(event, card, false));
    frame.addEventListener("dblclick", (event) => {
      if (!(event.target as HTMLElement).closest("button, [data-chart-resize]")) this.withChart(id, this.edit);
    });
    frame.addEventListener("keydown", (event) => this.handleKey(event, id));
    frame.querySelector("[data-chart-edit]")!.addEventListener("click", () => this.withChart(id, this.edit));
    frame.querySelector("[data-chart-remove]")!.addEventListener("click", () => this.withChart(id, this.remove));
    return card;
  }

  private withChart(id: number, action: (chart: SheetChart) => void): void {
    const chart = this.sheet?.charts.find((item) => item.id === id);
    if (chart && this.canEdit()) action(chart);
  }

  private begin(event: PointerEvent, id: number, frame: HTMLElement): void {
    const sheet = this.sheet;
    const chart = sheet?.charts.find((item) => item.id === id);
    const target = event.target as HTMLElement;
    if (!sheet || !chart || event.button !== 0 || target.closest("button")) return;
    this.select(id);
    frame.focus({ preventScroll: true });
    if (!this.canEdit()) return;
    event.preventDefault();
    this.drag = {
      sheet, chart, pointerId: event.pointerId, mode: target.closest("[data-chart-resize]") ? "resize" : "move",
      x: event.clientX, y: event.clientY, bounds: chart.bounds, moved: false,
    };
    frame.setPointerCapture(event.pointerId);
  }

  private preview(event: PointerEvent, card: ChartCard): void {
    const drag = this.drag;
    if (!drag || drag.pointerId !== event.pointerId) return;
    const dx = (event.clientX - drag.x) / this.zoom;
    const dy = (event.clientY - drag.y) / this.zoom;
    if (!drag.moved && (Math.abs(dx) + Math.abs(dy)) * this.zoom < 3) return;
    drag.moved = true;
    const original = drag.chart.bounds;
    drag.bounds = drag.mode === "move"
      ? { ...original, x: Math.max(0, original.x + dx), y: Math.max(0, original.y + dy) }
      : {
        ...original,
        width: Math.min(MAX_CHART_WIDTH, Math.max(MIN_CHART_WIDTH, original.width + dx)),
        height: Math.min(MAX_CHART_HEIGHT, Math.max(MIN_CHART_HEIGHT, original.height + dy)),
      };
    this.position(drag.sheet, card, drag.bounds);
    if (drag.mode === "resize") this.repaint(card, drag.chart, drag.bounds);
  }

  private finish(event: PointerEvent, card: ChartCard, commit: boolean): void {
    const drag = this.drag;
    if (!drag || drag.pointerId !== event.pointerId) return;
    this.drag = undefined;
    if (commit && drag.moved && this.sheet === drag.sheet) {
      this.move(drag.chart, drag.bounds);
    } else {
      this.position(drag.sheet, card, drag.chart.bounds);
      if (drag.mode === "resize") this.repaint(card, drag.chart, drag.chart.bounds);
    }
  }

  private position(sheet: Sheet, card: ChartCard, bounds: ImageRect): void {
    const { x, y } = cellScreenXY(sheet, bounds.x, bounds.y, this.sx, this.sy);
    const frame = card.frame;
    frame.style.left = `${x - INDEX_WIDTH}px`;
    frame.style.top = `${y - HEADER_HEIGHT}px`;
    frame.style.width = `${bounds.width}px`;
    frame.style.height = `${bounds.height}px`;
    const frozenWidth = sheet.freezeTotalWidth();
    const frozenHeight = sheet.freezeTotalHeight();
    const leftClip = bounds.x >= frozenWidth ? Math.max(0, frozenWidth + INDEX_WIDTH - x) : 0;
    const topClip = bounds.y >= frozenHeight ? Math.max(0, frozenHeight + HEADER_HEIGHT - y) : 0;
    frame.style.clipPath = leftClip || topClip ? `inset(${topClip}px 0 0 ${leftClip}px)` : "";
  }

  private repaint(card: ChartCard, chart: SheetChart, bounds: ImageRect, zoomChanged = false): void {
    if (!card.data) return;
    if (zoomChanged || card.draw.cssWidth !== bounds.width || card.draw.cssHeight !== bounds.height) {
      card.draw.resize(bounds.width, bounds.height, Math.min(this.zoom, 2));
    }
    paintChart(card.draw.ctx, chart, card.data, bounds.width, bounds.height);
  }

  private markSelected(): void {
    for (const [id, card] of this.cards) card.frame.classList.toggle("is-selected", id === this.selected);
  }

  private handleKey(event: KeyboardEvent, id: number): void {
    if (event.key === "Escape") {
      event.preventDefault();
      if (event.target instanceof HTMLElement) event.target.blur();
      this.select();
      return;
    }
    if (event.key === "Delete" || event.key === "Backspace") {
      event.preventDefault();
      this.withChart(id, this.remove);
      return;
    }
    if (event.target instanceof HTMLButtonElement) return;
    if (event.key === "Enter") {
      event.preventDefault();
      this.withChart(id, this.edit);
      return;
    }
    const moves: Partial<Record<string, [number, number]>> = {
      ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1],
    };
    const delta = moves[event.key];
    if (delta) {
      event.preventDefault();
      const step = event.shiftKey ? 10 : 1;
      this.withChart(id, (chart) => this.move(chart, {
        ...chart.bounds, x: Math.max(0, chart.bounds.x + delta[0] * step), y: Math.max(0, chart.bounds.y + delta[1] * step),
      }));
    }
  }
}
