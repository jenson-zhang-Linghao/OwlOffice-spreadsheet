import { getLocale, mountLocalized, t } from "../../i18n/locale";
import type { BorderMode, FormatAction } from "../../edit/FormatAction";
import { isChartKind, type ChartKind } from "../../model/SheetChart";
import type { FormatState, Workspace } from "../workspace/Workspace";
import { COMMA_FORMAT, NUMBER_FORMATS, PERCENT_FORMAT, formatPresetId } from "../../model/NumberFormat";
import { normalizeHex, swatchAttribute, syncPaletteTheme, type PaletteKind } from "./ColorPalette";
import { BORDER_LABELS, borderIcon, borderLineSample } from "./BorderIcon";
import { BORDER_TOOLS, isBorderLine, type BorderLine, type BorderTool } from "../../model/BorderLines";
import { cssFontFamily } from "../../model/FontFamily";
import { ensureFontOption } from "./Fonts";
import { RibbonIcons, ribbonButton } from "./RibbonIcons";

import { dataRibbonMarkup } from "./DataRibbon";
import { formulaRibbonMarkup, syncFormulaRibbon } from "./FormulaRibbon";
import { homeRibbonMarkup } from "./HomeRibbon";
import { insertRibbonMarkup } from "./InsertRibbon";
import { layoutRibbonMarkup, syncLayoutRibbon } from "./LayoutRibbon";
import type { PagePalette } from "../../model/PageLayout";
import { RibbonOverflow } from "./RibbonOverflow";
import { reviewRibbonMarkup, syncReviewRibbon, type CommentRibbonState } from "./ReviewRibbon";
import { syncViewRibbon, viewRibbonMarkup } from "./ViewRibbon";
import { placeSubmenu } from "../contextmenu/placeMenu";
import type { SpreadsheetToolbarButtons } from "../../spreadsheet";

const READ_ONLY_ACTIONS = new Set([
  "new", "open", "print", "language", "browse-mode", "copy", "find", "go-to", "show-formula-tab",
  "select-formulas", "select-constants", "select-blanks",
  "review-read-only", "review-statistics", "review-comment-prev", "review-comment-next",
  "review-comments-show", "review-note-prev", "review-note-next", "review-note-show", "review-notes-all",
  "view-zoom", "view-zoom-reset", "view-zoom-selection",
]);

const PROTECTED_SHEET_ACTIONS = new Set([
  ...READ_ONLY_ACTIONS, "save", "undo", "redo", "replace", "paste", "paste-text", "clear-contents",
  "insert-sheet", "delete-sheet", "rename-sheet", "review-protect-book", "review-protect-sheet", "review-recommend-read-only",
  "formula-insert", "formula-calculate-now", "formula-calculate-sheet",
]);

export interface RibbonActions {
  changeLanguage?(): void;
  enterBrowseMode?(): void;
  homeCommand?(command: string): void;
  formulaCommand?(command: string): void;
  dataCommand?(command: string): void;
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
  setBorderLine(line: BorderLine): void;
  setBorderColor(color: string): void;
  setBorderTool(tool: BorderTool): void;
  openMoreBorders(): void;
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
  toggleAutoFilter(): void;
  toggleFreeze(): void;
  insertFunction(name: string): void;
  togglePaintFormat(): void;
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
  private readonly borderMenu: HTMLElement;
  private borderFlyout?: { trigger: HTMLButtonElement; panel: HTMLElement };
  private readonly disabledWhileReading = new Set<HTMLButtonElement | HTMLSelectElement | HTMLInputElement>();
  private palette: PagePalette = "office";

  constructor(host: HTMLElement, private readonly actions: RibbonActions, options?: { templateMode?: boolean }) {
    this.el = host;
    this.templateMode = options?.templateMode === true;
    host.classList.add("ho-sheet-ribbon");
    mountLocalized(host, () => {
      host.innerHTML = this.markup();
    });
    this.borderMenu = host.querySelector("[data-border-menu]")!;
    this.borderMenu.addEventListener("pointerover", this.onBorderHover);
    this.borderMenu.addEventListener("scroll", this.onBorderScroll);
    this.overflowPanels = Array.from(host.querySelectorAll<HTMLElement>("[data-ribbon-overflow]"),
      (panel) => new RibbonOverflow(panel, () => this.closeDrops()));
    host.addEventListener("mousedown", this.onMouseDown);
    host.addEventListener("click", this.onClick);
    host.addEventListener("change", this.onChange);
    document.addEventListener("keydown", this.onKeyDown, true);
    document.addEventListener("mousedown", this.onDocumentMouseDown, true);
    window.addEventListener("resize", this.closeDrops);
    this.sync();
  }

  destroy(): void {
    this.closeDrops();
    this.borderMenu.removeEventListener("pointerover", this.onBorderHover);
    this.borderMenu.removeEventListener("scroll", this.onBorderScroll);
    window.removeEventListener("resize", this.closeDrops);
    for (const panel of this.overflowPanels) panel.destroy();
    document.removeEventListener("mousedown", this.onDocumentMouseDown, true);
    document.removeEventListener("keydown", this.onKeyDown, true);
  }

  setToolbarButtons(visibility: SpreadsheetToolbarButtons): void {
    const toolbar = this.el.querySelector<HTMLElement>(".ho-sheet-title-actions")!;
    const active = document.activeElement;
    for (const button of toolbar.querySelectorAll<HTMLButtonElement>("button[data-act]")) {
      const action = button.dataset.act as keyof SpreadsheetToolbarButtons;
      const visible = visibility[action];
      if (visible === undefined) continue;
      button.hidden = !visible;
    }
    for (const group of toolbar.querySelectorAll<HTMLElement>(".ho-sheet-quick-access")) {
      group.hidden = !group.querySelector("button:not([hidden])");
    }
    toolbar.hidden = !toolbar.querySelector(".ho-sheet-quick-access:not([hidden])");
    if (active instanceof HTMLButtonElement && toolbar.contains(active) && active.hidden) {
      this.el.querySelector<HTMLElement>("[data-ribbon-tab].is-on")?.focus();
    }
  }

  refreshLocale(): void {
    const recent = this.el.querySelector<HTMLElement>("[data-recent-functions]");
    if (recent) delete recent.dataset.functions;
    for (const panel of this.overflowPanels) panel.refresh();
  }

  sync(): void {
    for (const control of this.disabledWhileReading) control.disabled = false;
    this.disabledWhileReading.clear();
    const state = this.actions.formatState();
    this.syncLanguage();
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
    this.toggle("data-filter", state.autoFilter);
    this.setDisabled("data-clear", !state.autoFilter);
    this.setDisabled("data-reapply", !state.autoFilter);
    this.toggle("freeze", state.freeze);
    this.toggle("paintformat", state.paintFormat);
    this.setDisabled("insert-sheet", !state.canChangeSheetTabs);
    this.setDisabled("delete-sheet", !state.canChangeSheetTabs || state.visibleSheetCount < 2);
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
    this.syncBorders(state);
    if (state.readOnly || state.sheetProtected) this.disableEditingControls(state.readOnly);
  }

  private disableEditingControls(readOnly: boolean): void {
    const disable = (control: HTMLButtonElement | HTMLSelectElement | HTMLInputElement) => {
      if (control.disabled) return;
      control.disabled = true;
      this.disabledWhileReading.add(control);
    };
    const allowed = readOnly ? READ_ONLY_ACTIONS : PROTECTED_SHEET_ACTIONS;
    for (const button of this.el.querySelectorAll<HTMLButtonElement>("button[data-act]")) {
      const action = button.dataset.act!;
      if (!allowed.has(action) && (readOnly || !action.startsWith("autosum-"))) disable(button);
    }
    const selectors = [
      "select[data-select]", "[data-page-field]", "button[data-color]",
      "button[data-fill]", "button[data-border]", "button[data-numfmt]", "button[data-more-color]",
      "button[data-border-color]", "button[data-border-line]", "button[data-border-section]", "input[data-color-input=border]",
    ];
    if (readOnly) selectors.push("button[data-formula]");
    for (const control of this.el.querySelectorAll<HTMLButtonElement | HTMLSelectElement | HTMLInputElement>(selectors.join(", "))) {
      disable(control);
    }
    for (const toggle of this.el.querySelectorAll<HTMLButtonElement>("[data-drop-toggle]")) {
      const menu = toggle.closest(".ho-sheet-drop")?.querySelector(".ho-sheet-border-menu");
      if (menu && !menu.querySelector("button:enabled")) disable(toggle);
    }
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

  private onClick = (event: MouseEvent): void => {
    const el = event.target as HTMLElement;
    if (el.closest("button:disabled")) return;
    const more = el.closest<HTMLElement>("[data-more-color]");
    if (more?.dataset.moreColor) {
      this.openMoreColor(more.dataset.moreColor as PaletteKind);
      return;
    }
    const borderTrigger = el.closest<HTMLButtonElement>("[data-border-section]");
    if (borderTrigger) {
      this.openBorderFlyout(borderTrigger, event.detail === 0);
      return;
    }
    const border = el.closest<HTMLButtonElement>("[data-border-line], [data-border-color]");
    if (border) {
      const { borderLine, borderColor } = border.dataset;
      if (borderLine && isBorderLine(borderLine)) this.actions.setBorderLine(borderLine);
      if (borderColor) this.actions.setBorderColor(borderColor);
      this.closeBorderFlyout();
      return;
    }
    const chip = el.closest<HTMLElement>("[data-color], [data-fill], [data-border]");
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
        if (event.detail === 0 && drop.contains(this.borderMenu)) {
          this.borderMenu.querySelector<HTMLButtonElement>("button:enabled")?.focus({ preventScroll: true });
        }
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
    } else if (act === "language") {
      this.actions.changeLanguage?.();
    } else if (act === "browse-mode") {
      this.actions.enterBrowseMode?.();
    } else if (act === "new") {
      this.actions.newBlank();
    } else if (act === "open") {
      this.actions.openFile();
    } else if (act === "save") {
      this.actions.saveFile();
    } else if (act === "border-repeat") {
      this.actions.applyBorder(this.actions.formatState().lastBorder);
    } else if (act === "border-more") {
      this.actions.openMoreBorders();
    } else if (act?.startsWith("border-") && Object.hasOwn(BORDER_TOOLS, act.slice(7))) {
      this.actions.setBorderTool(act.slice(7) as BorderTool);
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
    } else if (act?.startsWith("data-")) {
      this.actions.dataCommand?.(act.slice(5));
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
    } else if (act === "autofilter") {
      this.actions.toggleAutoFilter();
    } else if (act === "freeze") {
      this.actions.toggleFreeze();
    } else if (act === "paintformat") {
      this.actions.togglePaintFormat();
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
    if (select.disabled) return;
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
    if (colorInput.dataset.colorInput === "border") {
      this.actions.setBorderColor(colorInput.value);
      this.closeBorderFlyout();
    }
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
    for (const panel of ["home", "insert", "layout", "formula", "data", "review", "view", "options"]) {
      this.el.querySelector(`.ho-sheet-ribbon-${panel}`)?.classList.toggle("is-on", name === panel);
    }
  }

  private closeDrops = (): void => {
    this.closeBorderFlyout();
    this.el.querySelectorAll(".ho-sheet-drop.is-open").forEach((drop) => {
      drop.classList.remove("is-open");
      drop.querySelector("[data-drop-toggle]")?.setAttribute("aria-expanded", "false");
    });
  };

  private placeDrop(drop: HTMLElement, toggle: HTMLElement): void {
    const menu = drop.querySelector<HTMLElement>(
      ":scope > :is(.ho-sheet-border-menu, .ho-sheet-palette, .ho-sheet-mark-menu, .ho-sheet-mark-palette)",
    );
    if (!menu) return;
    const anchor = toggle.getBoundingClientRect();
    const panel = this.el.getBoundingClientRect();
    const cap = Math.max(48, window.innerHeight - panel.bottom - 8);
    menu.style.maxHeight = `${cap}px`;
    const width = window.innerWidth;
    const right = width - menu.offsetWidth - 6;
    let left = Math.max(4, Math.min(anchor.left, right));
    if (menu === this.borderMenu) {
      const flyoutWidth = Math.min(242, (width - 16) / 2);
      const rightLimit = width - menu.offsetWidth - flyoutWidth - 4;
      const leftLimit = flyoutWidth + 4;
      if (left > rightLimit && left < leftLimit) {
        left = left - rightLimit <= leftLimit - left ? rightLimit : leftLimit;
      }
    }
    menu.style.left = `${left}px`;
    menu.style.top = `${Math.round(anchor.bottom + 3)}px`;
  }

  private onKeyDown = (event: KeyboardEvent): void => {
    if (!(event.target instanceof Node) || !this.el.contains(event.target)) return;
    const open = this.el.querySelector(".ho-sheet-drop.is-open");
    if (!open) return;
    if (open.contains(this.borderMenu) && this.handleBorderKeys(event)) {
      event.preventDefault();
      event.stopPropagation();
      return;
    }
    if (event.key === "Escape" && open) {
      event.preventDefault();
      event.stopPropagation();
      this.closeDrops();
      open.querySelector<HTMLElement>("[data-drop-toggle]")?.focus();
    }
  };

  private openMoreColor(kind: PaletteKind): void {
    const input = this.el.querySelector<HTMLInputElement>(`[data-color-input="${kind}"]`);
    if (!input) {
      return;
    }
    const state = this.actions.formatState();
    input.value = normalizeHex(kind === "border" ? state.borderColor : kind === "fill" ? state.bgcolor : state.color) || "#000000";
    input.click();
  }

  private markSelectedSwatch(kind: PaletteKind, value: string): void {
    const attr = swatchAttribute(kind);
    const current = normalizeHex(value);
    this.el.querySelectorAll<HTMLElement>(`[${attr}]`).forEach((button) => {
      button.classList.toggle("is-selected", normalizeHex(button.getAttribute(attr) ?? "") === current);
    });
  }

  private onBorderHover = (event: PointerEvent): void => {
    if (event.pointerType === "touch") return;
    const target = (event.target as HTMLElement).closest<HTMLButtonElement>("button");
    if (target?.dataset.borderSection) this.openBorderFlyout(target);
    else if (target) this.closeBorderFlyout();
  };

  private onBorderScroll = (): void => {
    const flyout = this.borderFlyout;
    if (!flyout) return;
    const anchor = flyout.trigger.getBoundingClientRect();
    const menu = this.borderMenu.getBoundingClientRect();
    if (anchor.bottom <= menu.top || anchor.top >= menu.bottom) this.closeBorderFlyout();
    else placeSubmenu(flyout.panel, this.borderMenu, flyout.trigger);
  };

  private openBorderFlyout(trigger: HTMLButtonElement, focus = false): void {
    if (trigger.disabled || !this.borderMenu.closest(".ho-sheet-drop.is-open")) return;
    const panel = this.el.querySelector<HTMLElement>(`[data-border-panel="${trigger.dataset.borderSection}"]`);
    if (!panel) return;
    if (this.borderFlyout?.trigger !== trigger) {
      this.closeBorderFlyout();
      this.borderFlyout = { trigger, panel };
      trigger.setAttribute("aria-expanded", "true");
      panel.hidden = false;
      placeSubmenu(panel, this.borderMenu, trigger);
    }
    if (focus) panel.querySelector<HTMLButtonElement>("button:enabled")?.focus({ preventScroll: true });
  }

  private closeBorderFlyout(restoreFocus = false): void {
    const flyout = this.borderFlyout;
    if (!flyout) return;
    this.borderFlyout = undefined;
    if (restoreFocus || flyout.panel.contains(document.activeElement)) flyout.trigger.focus({ preventScroll: true });
    flyout.panel.hidden = true;
    flyout.trigger.setAttribute("aria-expanded", "false");
  }

  private handleBorderKeys(event: KeyboardEvent): boolean {
    const active = document.activeElement;
    const flyout = this.borderFlyout;
    const inside = flyout?.panel.contains(active);
    if (flyout && (event.key === "Escape" || (event.key === "ArrowLeft" && inside))) {
      this.closeBorderFlyout(true);
      return true;
    }
    if (event.key === "ArrowRight" && active instanceof HTMLButtonElement && active.dataset.borderSection) {
      this.openBorderFlyout(active, true);
      return true;
    }
    if (!["ArrowUp", "ArrowDown", "Home", "End"].includes(event.key)) return false;
    const items = [...(inside ? flyout!.panel : this.borderMenu).querySelectorAll<HTMLButtonElement>("button:enabled")];
    if (!items.length) return false;
    if (!inside) this.closeBorderFlyout();
    const index = items.indexOf(active as HTMLButtonElement);
    const next = event.key === "Home" ? 0 : event.key === "End" ? items.length - 1
      : event.key === "ArrowDown" ? (index + 1) % items.length
        : index <= 0 ? items.length - 1 : index - 1;
    items[next].focus();
    return true;
  }

  private syncBorders(state: FormatState): void {
    const repeat = this.el.querySelector<HTMLButtonElement>("[data-act=border-repeat]")!;
    if (repeat.dataset.borderMode !== state.lastBorder) {
      repeat.dataset.borderMode = state.lastBorder;
      repeat.innerHTML = borderIcon(state.lastBorder);
      repeat.title = t("应用{0}", t(BORDER_LABELS[state.lastBorder]));
      repeat.setAttribute("aria-label", repeat.title);
    }
    const sample = this.el.querySelector<HTMLElement>("[data-border-line-sample]")!;
    if (sample.dataset.line !== state.borderLine) {
      sample.dataset.line = state.borderLine;
      sample.innerHTML = borderLineSample(state.borderLine);
    }
    this.el.querySelector<HTMLElement>("[data-border-swatch]")!.style.background = state.borderColor;
    this.markSelectedSwatch("border", state.borderColor);
    for (const line of this.el.querySelectorAll<HTMLElement>("[data-border-line]")) {
      line.setAttribute("aria-pressed", String(line.dataset.borderLine === state.borderLine));
    }
    for (const tool of Object.keys(BORDER_TOOLS)) {
      const button = this.el.querySelector(`[data-act="border-${tool}"]`)!;
      button.setAttribute("aria-pressed", String(state.borderTool === tool));
      button.classList.toggle("is-on", state.borderTool === tool);
    }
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
        <div class="ho-sheet-tabs-label">
          <button type="button" data-ribbon-tab="home" class="is-on">${t("开始")}</button>
          <button type="button" data-ribbon-tab="insert">${t("插入")}</button>
          <button type="button" data-ribbon-tab="layout">${t("页面布局")}</button>
          <button type="button" data-ribbon-tab="formula">${t("公式")}</button>
          <button type="button" data-ribbon-tab="data">${t("数据")}</button>
          <button type="button" data-ribbon-tab="review">${t("审阅")}</button>
          <button type="button" data-ribbon-tab="view">${t("视图")}</button>
          ${this.templateMode ? `<button type="button" data-ribbon-tab="options">${t("选项")}</button>` : ""}
        </div>
        <div class="ho-sheet-meta" data-meta></div>
        <div class="ho-sheet-save-status" data-save-status></div>
        <div class="ho-sheet-caption" data-caption tabindex="0" title="${t("点击选中后可复制")}">${t("未命名工作簿")}</div>
        <div class="ho-sheet-title-actions">
          <div class="ho-sheet-quick-access ho-sheet-history-actions" role="group" aria-label="${t("编辑历史")}">
            ${ribbonButton("undo", t("撤销"), RibbonIcons.undo)}
            ${ribbonButton("redo", t("重做"), RibbonIcons.redo)}
          </div>
          <div class="ho-sheet-quick-access ho-sheet-file-actions" role="group" aria-label="${t("文件操作")}">
            ${ribbonButton("new", t("新建工作簿"), RibbonIcons.fileNew)}
            ${ribbonButton("open", t("打开 Excel 或 CSV 文件"), RibbonIcons.fileOpen)}
            ${ribbonButton("save", t("保存工作簿"), RibbonIcons.fileSave)}
            ${this.actions.loadTemplate ? ribbonButton("load-template", t("加载模版"), RibbonIcons.fileTemplate) : ""}
            ${ribbonButton("print", t("打印预览"), RibbonIcons.print)}
          </div>
          ${this.actions.enterBrowseMode ? `
            <div class="ho-sheet-quick-access ho-sheet-browse-controls">
              <button type="button" data-act="browse-mode" title="${t("浏览模式")}">${t("浏览")}</button>
            </div>` : ""}
          ${this.actions.changeLanguage ? '<div class="ho-sheet-quick-access ho-sheet-language-control"><button type="button" data-act="language"></button></div>' : ""}
        </div>
      </div>
      ${homeRibbonMarkup()}
      ${insertRibbonMarkup()}
      ${layoutRibbonMarkup()}
      ${dataRibbonMarkup()}
      ${reviewRibbonMarkup()}
      ${viewRibbonMarkup()}
      ${formulaRibbonMarkup()}
      ${this.templateMode ? `
      <div class="ho-sheet-ribbon-options">
        <section class="ho-sheet-group">
          <div class="ho-sheet-group-body ho-sheet-options-cmds">
            ${ribbonCmd("edit-control", t("开启后，用该模版新建或加载的表格才会限制只能改可编辑格"), t("编辑控制"), RibbonIcons.editControl)}
          </div>
          <span>${t("使用模版时")}</span>
        </section>
        <section class="ho-sheet-group">
          <div class="ho-sheet-group-body ho-sheet-options-cmds">
            ${ribbonCmd("control-text", t("文本输入"), t("文本输入"), RibbonIcons.textA)}
            ${ribbonCmd("control-dropdown", t("下拉列表"), t("下拉列表"), RibbonIcons.controlDropdown)}
            ${ribbonCmd("control-switch", t("开关"), t("开关"), RibbonIcons.controlSwitch)}
            ${ribbonCmd("deny-edit", t("取消可编辑"), t("取消可编辑"), RibbonIcons.denyEdit)}
          </div>
          <span>${t("单元格控件")}</span>
        </section>
      </div>
      ` : ""}
    `;
  }

  private syncLanguage(): void {
    const button = this.el.querySelector<HTMLButtonElement>("[data-act=language]");
    if (!button) return;
    const english = getLocale() === "en";
    button.textContent = english ? "中文" : "EN";
    button.lang = english ? "zh-CN" : "en";
    button.title = english ? t("切换到中文") : t("切换到英文");
    button.setAttribute("aria-label", button.title);
  }
}

function ribbonCmd(act: string, title: string, label: string, svg: string): string {
  return `<button type="button" data-act="${act}" title="${title}" class="ho-sheet-ribbon-cmd">${svg}<span>${label}</span></button>`;
}
