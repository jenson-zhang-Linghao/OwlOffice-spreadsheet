import type { BorderMode, FormatAction } from "../../edit/FormatAction";
import { isChartKind, type ChartKind } from "../../model/SheetChart";
import type { FormatState, Workspace } from "../workspace/Workspace";
import { COMMA_FORMAT, NUMBER_FORMATS, PERCENT_FORMAT, formatPresetId } from "../../model/NumberFormat";
import { normalizeHex, syncPaletteTheme } from "./ColorPalette";
import { cssFontFamily } from "../../model/FontFamily";
import { ensureFontOption } from "./Fonts";
import { RibbonIcons, ribbonButton } from "./RibbonIcons";

import { formulaRibbonMarkup, syncFormulaRibbon } from "./FormulaRibbon";
import { homeRibbonMarkup, toolsRibbonMarkup } from "./HomeRibbon";
import { insertRibbonMarkup } from "./InsertRibbon";
import { layoutRibbonMarkup, syncLayoutRibbon } from "./LayoutRibbon";
import type { PagePalette } from "../../model/PageLayout";
import { RibbonOverflow } from "./RibbonOverflow";
import { reviewRibbonMarkup, syncReviewRibbon, type CommentRibbonState } from "./ReviewRibbon";
import { syncViewRibbon, viewRibbonMarkup } from "./ViewRibbon";

export interface RibbonActions {
  homeCommand?(command: string): void;
  formulaCommand?(command: string): void;
  pageLayoutCommand?(command: string): void;
  pageLayoutField?(field: string, value: string | boolean): void;
  viewCommand?(command: string): void;
  reviewCommand?(command: string): void;
  reviewNotes?(): ReturnType<Workspace["noteReviewState"]>;
  reviewComments?(): CommentRibbonState;
  viewField?(field: string, value: string | boolean): void;
  insertChart?(kind?: ChartKind): void;
  editChart?(): void;
  deleteChart?(): void;
  applyFormat(action: FormatAction): void;
  applyBorder(mode: BorderMode): void;
  undo(): void;
  redo(): void;
  newBlank(): void;
  openFile(): void;
  saveFile(): void;
  loadTemplate?: () => void;
  print(): void;
  find?: () => void;
  openReplace?: () => void;
  merge(): void;
  unmerge(): void;
  insertImage(): void;
  deleteImage(): void;
  toggleAutoFilter(): void;
  toggleFreeze(): void;
  insertFunction(name: string): void;
  togglePaintFormat(): void;
  setSelectionPriority(priority: number): void;
  setSelectionShape(shape: string): void;
  setSelectionVerdict(verdict: string): void;
  clearSelectionPriority(): void;
  clearSelectionShape(): void;
  unmarkSelection(): void;
  clearSheetMarks(): void;
  editNote(): void;
  deleteNote(): void;
  appendRowsBelow(): void;
  formatState(): FormatState;
  setEditControlEnabled?(on: boolean): void;
  setSelectionTextEdit?(): void;
  requestDropdownOptions?(): void;
  setSelectionSwitch?(): void;
  clearSelectionEditable?(): void;
}

export class Ribbon {
  readonly el: HTMLElement;
  private readonly templateMode: boolean;
  private readonly overflowPanels: RibbonOverflow[];
  private palette: PagePalette = "office";

  constructor(host: HTMLElement, private readonly actions: RibbonActions, options?: { templateMode?: boolean }) {
    this.el = host;
    this.templateMode = options?.templateMode === true;
    host.classList.add("ho-sheet-ribbon");
    host.innerHTML = this.markup();
    this.overflowPanels = Array.from(host.querySelectorAll<HTMLElement>("[data-ribbon-overflow]"),
      (panel) => new RibbonOverflow(panel, () => this.closeDrops()));
    host.addEventListener("mousedown", this.onMouseDown);
    host.addEventListener("click", this.onClick);
    host.addEventListener("change", this.onChange);
    document.addEventListener("keydown", this.onKeyDown, true);
    document.addEventListener("mousedown", this.onDocumentMouseDown, true);
    this.sync();
  }

  destroy(): void {
    for (const panel of this.overflowPanels) panel.destroy();
    document.removeEventListener("mousedown", this.onDocumentMouseDown, true);
    document.removeEventListener("keydown", this.onKeyDown, true);
  }

  sync(): void {
    const state = this.actions.formatState();
    syncViewRibbon(this.el, state);
    if (this.el.querySelector(".ho-sheet-ribbon-review.is-on")) {
      syncReviewRibbon(this.el, state, this.actions.reviewNotes?.(), this.actions.reviewComments?.());
    }
    syncFormulaRibbon(this.el, state.recentFunctions ?? [], state.showFormulas ?? false);
    if (state.pageLayout) {
      syncLayoutRibbon(this.el, state.pageLayout);
      if (this.palette !== state.pageLayout.palette) {
        this.palette = state.pageLayout.palette;
        syncPaletteTheme(this.el, this.palette);
      }
    }
    this.toggle("bold", state.bold);
    this.toggle("italic", state.italic);
    this.toggle("underline", state.underline);
    this.toggle("strike", state.strike);
    this.toggle("textwrap", state.textwrap);
    this.toggle("align-left", state.align === "left");
    this.toggle("align-center", state.align === "center");
    this.toggle("align-right", state.align === "right");
    this.toggle("valign-top", state.valign === "top");
    this.toggle("valign-middle", state.valign === "middle");
    this.toggle("valign-bottom", state.valign === "bottom");
    this.toggle("autofilter", state.autoFilter);
    this.toggle("freeze", state.freeze);
    this.toggle("paintformat", state.paintFormat);
    this.el.querySelector("[data-mark-toggle=note-mark]")?.classList.toggle("is-on", !!(state.selectionPriority || state.selectionShape || state.selectionVerdict || state.selectionHasNote));
    this.setDisabled("unmark", state.markCount === 0);
    this.setDisabled("unmark-sheet", state.markCount === 0);
    this.setDisabled("delete-note", !state.selectionHasNote);
    this.markSelectedChip("priority", state.selectionPriority ? String(state.selectionPriority) : "");
    this.markSelectedChip("shape", state.selectionShape ?? "");
    this.markSelectedChip("verdict", state.selectionVerdict ?? "");
    this.setDisabled("insert-sheet", !state.canChangeSheetTabs);
    this.setDisabled("delete-sheet", !state.canChangeSheetTabs || state.sheetNames.length < 2);
    this.setDisabled("undo", !state.canUndo);
    this.setDisabled("redo", !state.canRedo);
    this.setDisabled("edit-chart", !state.hasSelectedChart);
    this.setDisabled("delete-chart", !state.hasSelectedChart);
    for (const act of ["paste-formulas", "paste-format", "paste-transpose"]) {
      this.setDisabled(act, !state.hasClipboard);
    }
    this.toggle("edit-control", state.editControl);
    this.toggle("control-text", state.editControl && state.selectionEditable && !state.cellControl);
    this.toggle("control-dropdown", state.cellControl === "dropdown");
    this.toggle("control-switch", state.cellControl === "switch");
    this.setDisabled("control-text", !state.editControl);
    this.setDisabled("control-dropdown", !state.editControl);
    this.setDisabled("control-switch", !state.editControl);
    this.setDisabled("deny-edit", !state.editControl);
    const font = this.el.querySelector<HTMLSelectElement>("[data-select=font]");
    const size = this.el.querySelector<HTMLSelectElement>("[data-select=size]");
    const numFmt = this.el.querySelector<HTMLSelectElement>("[data-select=numfmt]");
    if (font) {
      ensureFontOption(font, state.fontFamily);
      font.value = state.fontFamily;
      font.style.fontFamily = cssFontFamily(state.fontFamily);
    }
    if (size) {
      const value = String(state.fontSizePt);
      if (!Array.from(size.options).some((option) => option.value === value)) {
        size.add(new Option(value, value));
      }
      size.value = value;
    }
    if (numFmt) {
      const preset = formatPresetId(state.numFmt);
      const match = NUMBER_FORMATS.find((item) => item.id === preset);
      numFmt.value = match?.code ?? "__custom__";
    }
    const caption = this.el.querySelector("[data-caption]");
    if (caption) {
      caption.textContent = state.caption;
    }
    const meta = this.el.querySelector("[data-meta]");
    if (meta) {
      meta.replaceChildren();
      for (const item of state.captionMeta ?? []) {
        const chip = document.createElement("span");
        chip.className = "ho-sheet-meta-item";
        const label = document.createElement("span");
        label.className = "ho-sheet-meta-label";
        label.textContent = item.label;
        const value = document.createElement("span");
        value.className = "ho-sheet-meta-value";
        value.textContent = item.value;
        chip.append(label, value);
        meta.append(chip);
      }
    }
    this.el.querySelector("[data-swatch=color]")?.setAttribute("fill", state.color);
    this.el.querySelector("[data-swatch=fill]")?.setAttribute("fill", state.bgcolor);
    this.markSelectedSwatch("color", state.color);
    this.markSelectedSwatch("fill", state.bgcolor);
  }

  private onMouseDown = (event: MouseEvent): void => {
    const target = event.target as HTMLElement;
    if (target.closest("select, option, input, textarea, [data-caption], [data-meta], [data-more-color]")) {
      return;
    }
    event.preventDefault();
  };

  private onDocumentMouseDown = (event: MouseEvent): void => {
    const target = event.target;
    if (target instanceof Node && this.el.contains(target)) {
      return;
    }
    this.closeDrops();
    const active = document.activeElement;
    if (active instanceof HTMLElement && this.el.contains(active)) {
      active.blur();
    }
  };

  private onClick = (event: Event): void => {
    const el = event.target as HTMLElement;
    const more = el.closest<HTMLElement>("[data-more-color]");
    if (more?.dataset.moreColor) {
      this.openMoreColor(more.dataset.moreColor as "color" | "fill");
      return;
    }
    const chip = el.closest<HTMLElement>("[data-color], [data-fill], [data-border], [data-priority], [data-shape], [data-verdict], [data-clear-priority], [data-clear-shape]");
    if (chip?.dataset.color) {
      this.actions.applyFormat({ type: "color", value: chip.dataset.color });
      this.closeDrops();
      this.sync();
      return;
    }
    if (chip?.dataset.fill) {
      this.actions.applyFormat({ type: "bgcolor", value: chip.dataset.fill });
      this.closeDrops();
      this.sync();
      return;
    }
    if (chip?.dataset.border) {
      this.actions.applyBorder(chip.dataset.border as BorderMode);
      this.closeDrops();
      this.sync();
      return;
    }
    if (chip?.dataset.priority) {
      this.actions.setSelectionPriority(Number(chip.dataset.priority));
      this.closeDrops();
      this.sync();
      return;
    }
    if (chip?.dataset.shape) {
      this.actions.setSelectionShape(chip.dataset.shape);
      this.closeDrops();
      this.sync();
      return;
    }
    if (chip?.dataset.verdict) {
      this.actions.setSelectionVerdict(chip.dataset.verdict);
      this.closeDrops();
      this.sync();
      return;
    }
    if (chip?.hasAttribute("data-clear-priority")) {
      this.actions.clearSelectionPriority();
      this.closeDrops();
      this.sync();
      return;
    }
    if (chip?.hasAttribute("data-clear-shape")) {
      this.actions.clearSelectionShape();
      this.closeDrops();
      this.sync();
      return;
    }
    const numFmt = el.closest<HTMLElement>("[data-numfmt]");
    if (numFmt?.dataset.numfmt) {
      this.actions.applyFormat({ type: "numFmt", value: numFmt.dataset.numfmt });
      this.closeDrops();
      this.sync();
      return;
    }
    const fn = el.closest<HTMLElement>("[data-formula]");
    if (fn?.dataset.formula) {
      this.actions.insertFunction(fn.dataset.formula);
      this.closeDrops();
      this.sync();
      return;
    }
    const caption = el.closest<HTMLElement>("[data-caption]");
    if (caption) {
      this.selectCaption(caption);
      return;
    }
    const tab = el.closest<HTMLElement>("[data-ribbon-tab]");
    if (tab?.dataset.ribbonTab) {
      this.switchTab(tab.dataset.ribbonTab);
      this.closeDrops();
      this.sync();
      return;
    }
    const toggle = el.closest<HTMLElement>("[data-drop-toggle]");
    if (toggle) {
      const drop = toggle.closest(".ho-sheet-drop");
      const open = drop?.classList.contains("is-open");
      this.closeDrops();
      if (!open && drop) {
        drop.classList.add("is-open");
        toggle.setAttribute("aria-expanded", "true");
        this.placeDrop(drop as HTMLElement, toggle);
      }
      return;
    }
    this.closeDrops();
    const target = el.closest<HTMLElement>("[data-act]");
    if (!target) {
      return;
    }
    const act = target.dataset.act;
    if (act === "undo") {
      this.actions.undo();
    } else if (act === "redo") {
      this.actions.redo();
    } else if (act === "new") {
      this.actions.newBlank();
    } else if (act === "open") {
      this.actions.openFile();
    } else if (act === "save") {
      this.actions.saveFile();
    } else if (act === "load-template") {
      this.actions.loadTemplate?.();
    } else if (act === "print") {
      this.actions.print();
    } else if (act === "find") {
      this.actions.find?.();
    } else if (act === "replace") {
      this.actions.openReplace?.();
    } else if (act === "merge") {
      this.actions.merge();
    } else if (act === "unmerge") {
      this.actions.unmerge();
    } else if (act === "insert-image") {
      this.actions.insertImage();
    } else if (act?.startsWith("layout-")) {
      this.actions.pageLayoutCommand?.(act.slice("layout-".length));
    } else if (act?.startsWith("view-")) {
      this.actions.viewCommand?.(act.slice("view-".length));
    } else if (act?.startsWith("review-")) {
      this.actions.reviewCommand?.(act.slice("review-".length));
    } else if (act?.startsWith("formula-")) {
      this.actions.formulaCommand?.(act.slice("formula-".length));
    } else if (act?.startsWith("insert-chart-")) {
      const kind = act.slice("insert-chart-".length);
      this.actions.insertChart?.(isChartKind(kind) ? kind : undefined);
    } else if (act === "edit-chart") {
      this.actions.editChart?.();
    } else if (act === "delete-chart") {
      this.actions.deleteChart?.();
    } else if (act === "show-formula-tab") {
      this.switchTab("formula");
    } else if (act === "delete-image") {
      this.actions.deleteImage();
    } else if (act === "autofilter") {
      this.actions.toggleAutoFilter();
    } else if (act === "freeze") {
      this.actions.toggleFreeze();
    } else if (act === "paintformat") {
      this.actions.togglePaintFormat();
    } else if (act === "unmark") {
      this.actions.unmarkSelection();
    } else if (act === "unmark-sheet") {
      this.actions.clearSheetMarks();
    } else if (act === "note" || act === "edit-note") {
      this.actions.editNote();
    } else if (act === "delete-note") {
      this.actions.deleteNote();
    } else if (act === "append-row") {
      this.actions.appendRowsBelow();
    } else if (act === "bold" || act === "italic" || act === "underline" || act === "strike" || act === "clear" || act === "textwrap") {
      this.actions.applyFormat({ type: act });
    } else if (act === "align-left" || act === "align-center" || act === "align-right") {
      this.actions.applyFormat({ type: "align", value: act.replace("align-", "") as "left" | "center" | "right" });
    } else if (act === "valign-top" || act === "valign-middle" || act === "valign-bottom") {
      this.actions.applyFormat({ type: "valign", value: act.replace("valign-", "") as "top" | "middle" | "bottom" });
    } else if (act === "num-percent") {
      this.actions.applyFormat({ type: "numFmt", value: PERCENT_FORMAT });
    } else if (act === "num-comma") {
      this.actions.applyFormat({ type: "numFmt", value: COMMA_FORMAT });
    } else if (act === "dec-more") {
      this.actions.applyFormat({ type: "decimal", value: 1 });
    } else if (act === "dec-less") {
      this.actions.applyFormat({ type: "decimal", value: -1 });
    } else if (act === "edit-control") {
      this.actions.setEditControlEnabled?.(!this.actions.formatState().editControl);
    } else if (act === "control-text") {
      this.actions.setSelectionTextEdit?.();
    } else if (act === "control-dropdown") {
      this.actions.requestDropdownOptions?.();
    } else if (act === "control-switch") {
      this.actions.setSelectionSwitch?.();
    } else if (act === "deny-edit") {
      this.actions.clearSelectionEditable?.();
    } else if (act) {
      this.actions.homeCommand?.(act);
    }
    this.sync();
  };

  private onChange = (event: Event): void => {
    const select = event.target as HTMLSelectElement | HTMLInputElement;
    if (select.dataset.pageField) {
      const value = select instanceof HTMLInputElement && select.type === "checkbox" ? select.checked : select.value;
      this.actions.pageLayoutField?.(select.dataset.pageField, value);
      this.sync();
      return;
    }
    if (select.dataset.viewField) {
      const value = select instanceof HTMLInputElement && select.type === "checkbox" ? select.checked : select.value;
      this.actions.viewField?.(select.dataset.viewField, value);
      this.sync();
      return;
    }
    if (select.dataset.select === "font") {
      this.actions.applyFormat({ type: "fontFamily", value: select.value });
    }
    if (select.dataset.select === "size") {
      this.actions.applyFormat({ type: "fontSizePt", value: Number(select.value) });
    }
    if (select.dataset.select === "numfmt" && select.value !== "__custom__") {
      this.actions.applyFormat({ type: "numFmt", value: select.value });
    }
    const colorInput = event.target as HTMLInputElement;
    if (colorInput.dataset.colorInput === "color" || colorInput.dataset.colorInput === "fill") {
      const value = colorInput.value;
      this.actions.applyFormat({
        type: colorInput.dataset.colorInput === "fill" ? "bgcolor" : "color",
        value,
      });
      this.closeDrops();
    }
    this.sync();
  };

  private selectCaption(caption: HTMLElement): void {
    const range = document.createRange();
    range.selectNodeContents(caption);
    const selection = window.getSelection();
    selection?.removeAllRanges();
    selection?.addRange(range);
  }

  private switchTab(name: string): void {
    this.el.querySelectorAll("[data-ribbon-tab]").forEach((button) => {
      button.classList.toggle("is-on", button.getAttribute("data-ribbon-tab") === name);
    });
    for (const panel of ["home", "insert", "layout", "tools", "formula", "review", "view", "options"]) {
      this.el.querySelector(`.ho-sheet-ribbon-${panel}`)?.classList.toggle("is-on", name === panel);
    }
  }

  private closeDrops(): void {
    this.el.querySelectorAll(".ho-sheet-drop.is-open").forEach((drop) => {
      drop.classList.remove("is-open");
      drop.querySelector("[data-drop-toggle]")?.setAttribute("aria-expanded", "false");
    });
  }

  private placeDrop(drop: HTMLElement, toggle: HTMLElement): void {
    const menu = drop.querySelector<HTMLElement>(":scope > div:last-child");
    if (!menu) return;
    const anchor = toggle.getBoundingClientRect();
    const panel = this.el.getBoundingClientRect();
    const cap = Math.max(48, window.innerHeight - panel.bottom - 8);
    menu.style.maxHeight = `${cap}px`;
    menu.style.left = `${Math.max(4, Math.min(anchor.left, window.innerWidth - menu.offsetWidth - 6))}px`;
    menu.style.top = `${Math.round(anchor.bottom + 3)}px`;
  }

  private onKeyDown = (event: KeyboardEvent): void => {
    const open = this.el.querySelector(".ho-sheet-drop.is-open");
    if (event.key === "Escape" && open) {
      event.preventDefault();
      event.stopPropagation();
      this.closeDrops();
      open.querySelector<HTMLElement>("[data-drop-toggle]")?.focus();
    }
  };

  private openMoreColor(kind: "color" | "fill"): void {
    const input = this.el.querySelector<HTMLInputElement>(`[data-color-input="${kind}"]`);
    if (!input) {
      return;
    }
    const state = this.actions.formatState();
    input.value = normalizeHex(kind === "fill" ? state.bgcolor : state.color) || "#000000";
    input.click();
  }

  private markSelectedSwatch(kind: "color" | "fill", value: string): void {
    const attr = kind === "color" ? "data-color" : "data-fill";
    const current = normalizeHex(value);
    this.el.querySelectorAll<HTMLElement>(`[${attr}]`).forEach((button) => {
      button.classList.toggle("is-selected", normalizeHex(button.getAttribute(attr) ?? "") === current);
    });
  }

  private markSelectedChip(kind: "priority" | "shape" | "verdict", value: string): void {
    const attr = kind === "priority" ? "data-priority" : kind === "shape" ? "data-shape" : "data-verdict";
    this.el.querySelectorAll<HTMLElement>(`[${attr}]`).forEach((button) => {
      button.classList.toggle("is-selected", (button.getAttribute(attr) ?? "") === value);
    });
  }

  private toggle(act: string, on: boolean): void {
    this.el.querySelector(`[data-act="${act}"]`)?.classList.toggle("is-on", on);
  }

  private setDisabled(act: string, disabled: boolean): void {
    const button = this.el.querySelector<HTMLButtonElement>(`[data-act="${act}"]`);
    if (button) {
      button.disabled = disabled;
    }
  }

  private markup(): string {
    return `
      <div class="ho-sheet-ribbon-title">
        <div class="ho-sheet-brand">表格</div>
        <div class="ho-sheet-tabs-label">
          <button type="button" data-ribbon-tab="home" class="is-on">开始</button>
          <button type="button" data-ribbon-tab="insert">插入</button>
          <button type="button" data-ribbon-tab="layout">页面布局</button>
          <button type="button" data-ribbon-tab="formula">公式</button>
          <button type="button" data-ribbon-tab="review">审阅</button>
          <button type="button" data-ribbon-tab="view">视图</button>
          <button type="button" data-ribbon-tab="tools">工具</button>
          ${this.templateMode ? `<button type="button" data-ribbon-tab="options">选项</button>` : ""}
        </div>
        <div class="ho-sheet-quick-access ho-sheet-history-actions" role="group" aria-label="编辑历史">
          ${ribbonButton("undo", "撤销", RibbonIcons.undo)}
          ${ribbonButton("redo", "重做", RibbonIcons.redo)}
        </div>
        <div class="ho-sheet-meta" data-meta></div>
        <div class="ho-sheet-save-status" data-save-status></div>
        <div class="ho-sheet-caption" data-caption tabindex="0" title="点击选中后可复制">未命名工作簿</div>
        <div class="ho-sheet-quick-access ho-sheet-file-actions" role="group" aria-label="文件操作">
          ${ribbonButton("new", "新建工作簿", RibbonIcons.fileNew)}
          ${ribbonButton("open", "打开 Excel 工作簿", RibbonIcons.fileOpen)}
          ${ribbonButton("save", "保存 Excel 工作簿", RibbonIcons.fileSave)}
          ${this.actions.loadTemplate ? ribbonButton("load-template", "加载模版", RibbonIcons.fileTemplate) : ""}
          ${ribbonButton("print", "打印预览", RibbonIcons.print)}
        </div>
      </div>
      ${homeRibbonMarkup()}
      ${insertRibbonMarkup()}
      ${layoutRibbonMarkup()}
      ${reviewRibbonMarkup()}
      ${viewRibbonMarkup()}
      ${toolsRibbonMarkup()}
      ${formulaRibbonMarkup()}
      ${this.templateMode ? `
      <div class="ho-sheet-ribbon-options">
        <section class="ho-sheet-group">
          <div class="ho-sheet-group-body ho-sheet-options-cmds">
            ${ribbonCmd("edit-control", "开启后，用该模版新建或加载的表格才会限制只能改可编辑格", "编辑控制", RibbonIcons.editControl)}
          </div>
          <span>使用模版时</span>
        </section>
        <section class="ho-sheet-group">
          <div class="ho-sheet-group-body ho-sheet-options-cmds">
            ${ribbonCmd("control-text", "文本输入", "文本输入", RibbonIcons.textA)}
            ${ribbonCmd("control-dropdown", "下拉列表", "下拉列表", RibbonIcons.controlDropdown)}
            ${ribbonCmd("control-switch", "开关", "开关", RibbonIcons.controlSwitch)}
            ${ribbonCmd("deny-edit", "取消可编辑", "取消可编辑", RibbonIcons.denyEdit)}
          </div>
          <span>单元格控件</span>
        </section>
      </div>
      ` : ""}
    `;
  }
}

function ribbonCmd(act: string, title: string, label: string, svg: string): string {
  return `<button type="button" data-act="${act}" title="${title}" class="ho-sheet-ribbon-cmd">${svg}<span>${label}</span></button>`;
}
