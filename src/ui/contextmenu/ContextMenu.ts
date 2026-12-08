import { t } from "../../i18n/locale";
import { placeContextMenu, placeSubmenu } from "./placeMenu";
import { noteMarkMenuMarkup } from "../ribbon/MarkPalette";
import { RibbonIcons, ribbonOutline } from "../ribbon/RibbonIcons";

export type ContextMenuKind = "cell" | "row" | "column" | "sheet" | "image";

export type MenuAction =
  | "cut" | "copy" | "paste" | "paste-values" | "paste-formulas" | "paste-format" | "paste-transpose" | "paste-text"
  | "edit-cell" | "open-link" | "format-cells" | "clear-contents" | "clear-formats" | "clear-notes" | "clear-all" | "find"
  | "insert-row" | "append-row" | "insert-column" | "delete-row" | "delete-column"
  | "row-height" | "autofit-row" | "column-width" | "autofit-column"
  | "hide-rows" | "hide-columns" | "unhide-rows" | "unhide-columns" | "unhide-all-rows" | "unhide-all-columns"
  | "sort-asc" | "sort-desc" | "filter-view" | "filter-value" | "filter-clear-column" | "autofilter"
  | "merge" | "unmerge" | "insert-image" | "delete-image" | "freeze"
  | "set-priority" | "set-shape" | "set-verdict" | "unmark" | "unmark-sheet"
  | "cell-comment" | "delete-cell-comment" | "edit-note" | "delete-note" | "toggle-note"
  | "deny-edit" | "control-text" | "control-dropdown" | "control-switch";

export interface GridMenuState {
  kind: ContextMenuKind;
  readOnly: boolean;
  sheetProtected: boolean;
  editable: boolean;
  activeCellEditable: boolean;
  structureEditable: boolean;
  canFormat: boolean;
  canCopy: boolean;
  singleArea: boolean;
  canMerge: boolean;
  canUnmerge: boolean;
  internalCopy: boolean;
  deleteRows: boolean;
  deleteColumns: boolean;
  hideRows: boolean;
  hideColumns: boolean;
  unhideRows: boolean;
  unhideColumns: boolean;
  hasComment: boolean;
  hasNote: boolean;
  hasLink?: boolean;
  noteShown: boolean;
  templateControls: boolean;
  canSort: boolean;
  hasFilter: boolean;
  canFilterValue: boolean;
  hasColumnFilter: boolean;
  filterActive: boolean;
  frozen: boolean;
}

const pencil = ribbonOutline('<path d="m5 15 11-11 4 4L9 19H5zM14 6l4 4"/>');
const erase = ribbonOutline('<path d="m3.5 14 9.7-9.7 6.5 6.5-8 8H8zM9 8l7 7M12 19h9"/>');

function item(action: MenuAction, label: string, enabled = true, icon = "", shortcut = ""): string {
  return `<button type="button" role="menuitem" tabindex="-1" data-act="${action}"${enabled ? "" : " disabled"}>
    ${icon}<span>${label}</span>${shortcut ? `<kbd>${shortcut}</kbd>` : ""}
  </button>`;
}

function submenu(label: string, items: string, enabled = true, icon = ""): string {
  return `<div class="ho-sheet-submenu" role="none">
    <button type="button" role="menuitem" tabindex="-1" class="ho-sheet-submenu-trigger"
      aria-haspopup="menu" aria-expanded="false"${enabled ? "" : " disabled"}>
      ${icon}<span>${label}</span><span class="ho-sheet-submenu-arrow" aria-hidden="true">›</span>
    </button>
    <div class="ho-sheet-contextmenu ho-sheet-submenu-panel" role="menu" aria-label="${label}">${items}</div>
  </div>`;
}

function menuMarkup(state: GridMenuState): string {
  const { kind, editable, activeCellEditable, structureEditable, canCopy, canFormat, singleArea, internalCopy } = state;
  const separator = '<div class="ho-sheet-contextmenu-split" role="separator"></div>';
  const group = (...entries: string[]) => entries.filter(Boolean).join(separator);
  if (kind === "image") return item("delete-image", t("删除图片"), structureEditable, RibbonIcons.deleteCells);

  const clipboard = [
    item("cut", t("剪切"), editable && canCopy && !state.sheetProtected, RibbonIcons.cut),
    item("copy", t("复制"), canCopy, RibbonIcons.copy),
    item("paste", t("粘贴"), editable && singleArea, RibbonIcons.paste),
    submenu(t("选择性粘贴"), [
      item("paste-values", t("值"), internalCopy, RibbonIcons.textA),
      item("paste-formulas", t("公式"), internalCopy, RibbonIcons.fx),
      item("paste-format", t("格式"), internalCopy, RibbonIcons.paint),
      item("paste-transpose", t("转置"), internalCopy),
      item("paste-text", t("纯文本")),
    ].join(""), editable && singleArea && !state.sheetProtected),
  ].join("");
  const contents = item("clear-contents", t("清除内容"), editable, erase, "Delete");
  const format = item("format-cells", t("设置单元格格式…"), canFormat, RibbonIcons.cellFormat);
  if (kind === "row" || kind === "column") {
    const row = kind === "row";
    return group(clipboard, [
      item(row ? "insert-row" : "insert-column", row ? t("插入行") : t("插入列"), structureEditable && singleArea, RibbonIcons.insertCells),
      item(row ? "delete-row" : "delete-column", row ? t("删除行") : t("删除列"),
        structureEditable && singleArea && (row ? state.deleteRows : state.deleteColumns), RibbonIcons.deleteCells),
      contents,
    ].join(""), [
      item(row ? "row-height" : "column-width", row ? t("行高…") : t("列宽…"), structureEditable),
      item(row ? "autofit-row" : "autofit-column", row ? t("自动调整行高") : t("自动调整列宽"), structureEditable),
      item(row ? "hide-rows" : "hide-columns", row ? t("隐藏行") : t("隐藏列"), row ? state.hideRows : state.hideColumns),
      item(row ? "unhide-rows" : "unhide-columns", row ? t("取消隐藏行") : t("取消隐藏列"), row ? state.unhideRows : state.unhideColumns),
      format,
    ].join(""));
  }

  const clear = submenu(t("清除"), [
    contents,
    item("clear-formats", t("清除格式"), canFormat),
    item("clear-notes", t("清除批注和注释"), editable && !state.sheetProtected),
    item("clear-all", t("清除全部"), canFormat),
  ].join(""), editable, erase);
  if (kind === "sheet") return group(clipboard, clear + format,
    item("unhide-all-rows", t("取消隐藏所有行"), state.unhideRows) + item("unhide-all-columns", t("取消隐藏所有列"), state.unhideColumns));

  const dimensions = [
    submenu(t("插入"), [
      item("insert-row", t("整行")),
      item("insert-column", t("整列")),
      item("append-row", t("在下方追加行…")),
    ].join(""), structureEditable && singleArea, RibbonIcons.insertCells),
    submenu(t("删除"), [
      item("delete-row", t("整行"), state.deleteRows),
      item("delete-column", t("整列"), state.deleteColumns),
    ].join(""), structureEditable && singleArea, RibbonIcons.deleteCells),
    clear,
  ].join("");
  const data = [
    submenu(t("排序"), item("sort-asc", t("升序")) + item("sort-desc", t("降序")), state.canSort, RibbonIcons.sortFilter),
    submenu(t("筛选"), [
      item("filter-value", t("按所选单元格的值筛选"), state.canFilterValue),
      item("filter-view", t("打开该列筛选菜单"), state.hasFilter),
      item("filter-clear-column", t("清除该列筛选"), state.hasColumnFilter),
      item("autofilter", state.filterActive ? t("关闭自动筛选") : t("开启自动筛选"), structureEditable),
    ].join(""), state.hasFilter || structureEditable),
    item("find", t("查找…"), true, RibbonIcons.find),
  ].join("");
  const discussion = [
    item("cell-comment", state.hasComment ? t("显示批注") : t("新建批注"), state.hasComment || (activeCellEditable && !state.hasNote && !state.sheetProtected), RibbonIcons.note),
    state.hasComment ? item("delete-cell-comment", t("删除批注"), activeCellEditable && !state.sheetProtected) : "",
    !state.hasComment ? item("edit-note", state.hasNote ? t("编辑注释") : t("新建注释"), activeCellEditable && !state.sheetProtected) : "",
    state.hasNote ? item("toggle-note", state.noteShown ? t("隐藏注释") : t("显示注释")) + item("delete-note", t("删除注释"), activeCellEditable && !state.sheetProtected) : "",
  ].join("");
  const other = [
    item("merge", t("合并单元格"), state.canMerge),
    item("unmerge", t("取消合并单元格"), state.canUnmerge),
    item("insert-image", t("插入图片…"), structureEditable, RibbonIcons.image),
    item("freeze", state.frozen ? t("取消冻结窗格") : t("冻结窗格"), !state.readOnly && !state.sheetProtected),
  ].join("");
  const template = state.templateControls ? submenu(t("可编辑"), [
    item("control-text", t("文本输入")),
    item("control-dropdown", t("下拉列表…")),
    item("control-switch", t("开关")),
    item("deny-edit", t("取消可编辑")),
  ].join("")) : "";
  return group(clipboard, dimensions, data, discussion,
    state.hasLink ? item("open-link", t("打开超链接")) : "",
    format + item("edit-cell", t("编辑单元格"), activeCellEditable, pencil, "F2") +
    submenu(t("标记"), noteMarkMenuMarkup(false), !state.readOnly) + submenu(t("其他操作"), other, !state.readOnly) + template);
}

export class ContextMenu {
  readonly el = document.createElement("div");
  private openSubmenu?: HTMLElement;
  private previousFocus?: HTMLElement;

  constructor(private readonly onAction: (action: MenuAction, value?: string) => void, private readonly overlayHost = document.body) {
    this.el.className = "ho-sheet-contextmenu ho-sheet-grid-menu";
    this.el.hidden = true;
    this.el.setAttribute("role", "menu");
    this.el.setAttribute("aria-label", t("工作表右键菜单"));
    this.el.tabIndex = -1;
    this.el.addEventListener("mouseover", this.onHover);
    this.el.addEventListener("click", this.onClick);
    this.el.addEventListener("keydown", this.onKey);
    this.el.addEventListener("scroll", () => this.closeSubmenu(), { passive: true });
    document.addEventListener("pointerdown", this.onDocumentPointer, true);
    window.addEventListener("resize", this.onResize);
  }

  show(state: GridMenuState, x: number, y: number, keyboard = false): void {
    this.hide();
    const active = document.activeElement;
    this.previousFocus = active instanceof HTMLElement ? active : undefined;
    this.el.innerHTML = menuMarkup(state);
    for (const button of this.el.querySelectorAll<HTMLButtonElement>(".ho-sheet-mark-menu button")) {
      button.setAttribute("role", "menuitem");
      button.tabIndex = -1;
    }
    placeContextMenu(this.el, x, y, this.overlayHost);
    this.el.scrollTop = 0;
    this.el.focus({ preventScroll: true });
    if (keyboard) this.items(this.el)[0]?.focus();
  }

  hide(restoreFocus = false): void {
    if (this.el.hidden) return;
    this.closeSubmenu();
    this.el.hidden = true;
    this.el.remove();
    if (restoreFocus) this.previousFocus?.focus({ preventScroll: true });
    this.previousFocus = undefined;
  }

  destroy(): void {
    this.hide();
    document.removeEventListener("pointerdown", this.onDocumentPointer, true);
    window.removeEventListener("resize", this.onResize);
  }

  private onDocumentPointer = (event: PointerEvent): void => {
    if (!this.el.contains(event.target as Node)) this.hide();
  };

  private onResize = (): void => this.hide(true);

  private onHover = (event: MouseEvent): void => {
    const button = (event.target as HTMLElement).closest<HTMLButtonElement>("button");
    if (!button) return;
    const submenu = button.closest<HTMLElement>(".ho-sheet-submenu");
    if (button.matches(".ho-sheet-submenu-trigger") && submenu && !button.disabled) this.showSubmenu(submenu);
    else if (!submenu || submenu !== this.openSubmenu) this.closeSubmenu();
  };

  private onClick = (event: MouseEvent): void => {
    const button = (event.target as HTMLElement).closest<HTMLButtonElement>("button");
    if (!button || button.disabled || !this.el.contains(button)) return;
    if (button.matches(".ho-sheet-submenu-trigger")) {
      this.showSubmenu(button.parentElement!, true);
      return;
    }
    const { act, priority, shape, verdict } = button.dataset;
    const action = priority ? "set-priority" : shape ? "set-shape" : verdict ? "set-verdict" : act as MenuAction | undefined;
    if (!action) return;
    this.hide(true);
    this.onAction(action, priority ?? shape ?? verdict);
  };

  private onKey = (event: KeyboardEvent): void => {
    const focused = document.activeElement as HTMLElement;
    const panel = focused.closest<HTMLElement>(".ho-sheet-submenu-panel");
    const trigger = focused.closest<HTMLButtonElement>(".ho-sheet-submenu-trigger");
    if (event.key === "Escape" || (event.key === "ArrowLeft" && panel)) {
      event.preventDefault();
      event.stopPropagation();
      if (this.openSubmenu) this.closeSubmenu(true);
      else this.hide(true);
      return;
    }
    if (event.key === "Tab") {
      this.hide(true);
      return;
    }
    if (event.key === "ArrowRight" && trigger && !trigger.disabled) {
      event.preventDefault();
      this.showSubmenu(trigger.parentElement!, true);
      return;
    }
    if (!["ArrowUp", "ArrowDown", "Home", "End"].includes(event.key)) return;
    event.preventDefault();
    event.stopPropagation();
    if (!panel) this.closeSubmenu();
    const buttons = this.items(panel ?? this.el);
    if (!buttons.length) return;
    const index = buttons.indexOf(focused as HTMLButtonElement);
    const next = event.key === "Home" ? 0 : event.key === "End" ? buttons.length - 1
      : index < 0 ? (event.key === "ArrowUp" ? buttons.length - 1 : 0)
        : (index + (event.key === "ArrowUp" ? -1 : 1) + buttons.length) % buttons.length;
    buttons[next].focus();
  };

  private items(container: HTMLElement): HTMLButtonElement[] {
    return [...container.querySelectorAll<HTMLButtonElement>("button:not(:disabled)")].filter((button) =>
      button.closest(".ho-sheet-submenu-panel") === (container === this.el ? null : container));
  }

  private showSubmenu(submenu: HTMLElement, focus = false): void {
    const panel = submenu.querySelector<HTMLElement>(".ho-sheet-submenu-panel")!;
    if (this.openSubmenu !== submenu) {
      this.closeSubmenu();
      this.openSubmenu = submenu;
      submenu.classList.add("is-open");
      const toggle = submenu.querySelector<HTMLButtonElement>(".ho-sheet-submenu-trigger")!;
      toggle.setAttribute("aria-expanded", "true");
      placeSubmenu(panel, this.el);
    }
    if (focus) this.items(panel)[0]?.focus();
  }

  private closeSubmenu(focus = false): void {
    const open = this.openSubmenu;
    if (!open) return;
    this.openSubmenu = undefined;
    open.classList.remove("is-open");
    const toggle = open.querySelector<HTMLButtonElement>(".ho-sheet-submenu-trigger")!;
    toggle.setAttribute("aria-expanded", "false");
    if (focus || open.querySelector(".ho-sheet-submenu-panel")?.contains(document.activeElement)) toggle.focus();
  }
}
