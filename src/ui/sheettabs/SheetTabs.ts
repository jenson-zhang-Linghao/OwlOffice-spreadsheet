import { mountLocalized, t } from "../../i18n/locale";
import { placeContextMenu } from "../contextmenu/placeMenu";
import { ribbonOutline } from "../ribbon/RibbonIcons";
import type { Workspace } from "../workspace/Workspace";
import { SheetPicker } from "./SheetPicker";

export function dropSheetIndex(from: number, over: number, after: boolean): number {
  let to = after ? over + 1 : over;
  if (from < to) {
    to -= 1;
  }
  return to;
}

export class SheetTabs {
  readonly el: HTMLElement;
  private readonly menu: HTMLElement;
  private readonly list: HTMLElement;
  private readonly prevBtn: HTMLButtonElement;
  private readonly nextBtn: HTMLButtonElement;
  private readonly addBtn: HTMLButtonElement;
  private readonly picker: SheetPicker;
  private readonly resizeObserver: ResizeObserver;
  private names: string[] = [];
  private visibleIndices: number[] = [];
  private hiddenIndices: number[] = [];
  private activeIndex = -1;
  private editable = false;
  private menuIndex = -1;
  private dragFrom = -1;

  constructor(host: HTMLElement, private readonly workspace: Workspace) {
    this.el = host;
    host.classList.add("ho-sheet-tabs");
    const nav = document.createElement("div");
    nav.className = "ho-sheet-tab-nav";
    this.prevBtn = createTabArrow("scroll-left", true);
    this.nextBtn = createTabArrow("scroll-right", false);
    const pickerButton = document.createElement("button");
    pickerButton.type = "button";
    pickerButton.className = "ho-sheet-tab-arrow ho-sheet-picker-toggle";
    pickerButton.dataset.act = "list";
    pickerButton.setAttribute("aria-expanded", "false");
    pickerButton.innerHTML = ribbonOutline('<rect x="4" y="4" width="16" height="16" rx="2"/><path d="M8 8h8m-8 4h8m-8 4h8"/>');
    nav.append(this.prevBtn, this.nextBtn, pickerButton);
    this.list = document.createElement("div");
    this.list.className = "ho-sheet-tab-list";
    this.list.setAttribute("role", "tablist");
    this.addBtn = document.createElement("button");
    this.addBtn.type = "button";
    this.addBtn.className = "ho-sheet-tab-add";
    this.addBtn.dataset.act = "add";
    this.addBtn.innerHTML = ribbonOutline('<path d="M12 5v14M5 12h14"/>');
    host.replaceChildren(nav, this.list, this.addBtn);
    mountLocalized(host, () => {
      for (const [button, label] of [
        [this.prevBtn, t("向左滚动页签")], [this.nextBtn, t("向右滚动页签")],
        [pickerButton, t("查找和切换工作表")], [this.addBtn, t("新增工作表")],
      ] as const) {
        button.title = label;
        button.setAttribute("aria-label", label);
      }
      this.list.setAttribute("aria-label", t("工作表"));
    });
    this.picker = new SheetPicker(pickerButton, () => this.workspace.workbook, (index) => this.activateTab(index), workspace.overlayHost);

    this.menu = document.createElement("div");
    this.menu.className = "ho-sheet-contextmenu ho-sheet-tab-menu";
    this.menu.setAttribute("role", "menu");
    this.menu.hidden = true;
    mountLocalized(this.menu, () => {
      this.menu.innerHTML = `
        <div class="ho-sheet-tab-menu-name" role="presentation" aria-hidden="true"></div>
        ${menuButton("new-sheet", t("新增工作表"), '<path d="M13 4H5v16h9m2-12v8m-4-4h8M8 8h2m-2 4h1"/>')}
        ${menuButton("rename", t("重命名"), '<path d="m5 16 11-11 3 3L8 19H5zm9-9 3 3"/>', "F2")}
        <div class="ho-sheet-contextmenu-split" role="separator"></div>
        ${menuButton("move-left", t("向左移动"), '<path d="M6 12h13m-9-4-4 4 4 4M3 6v12"/>')}
        ${menuButton("move-right", t("向右移动"), '<path d="M5 12h13m-4-4 4 4-4 4m7-10v12"/>')}
        ${menuButton("hide", t("隐藏工作表"), '<path d="M4 6h16v12H4zM4 20 20 4"/>')}
        ${menuButton("unhide", t("取消隐藏工作表…"), '<path d="M3 12s3-6 9-6 9 6 9 6-3 6-9 6-9-6-9-6z"/><circle cx="12" cy="12" r="2"/>')}
        <div class="ho-sheet-contextmenu-split" role="separator"></div>
        ${menuButton("delete", t("删除工作表"), '<path d="M4 7h16M7 7l1 13h8l1-13M9 7V4h6v3m-5 3v7m4-7v7"/>')}
      `;
    });
    this.menu.addEventListener("click", this.onMenuClick);
    this.list.addEventListener("mousedown", (event) => {
      if (event.button === 0 && this.workspace.isFormulaEditing() &&
        (event.target as HTMLElement).closest("[data-sheet]")) event.preventDefault();
    });
    host.addEventListener("click", this.onClick);
    host.addEventListener("dblclick", this.onDbl);
    host.addEventListener("contextmenu", this.onContextMenu);
    host.addEventListener("keydown", this.onTabKey);
    this.list.addEventListener("dragstart", this.onDragStart);
    this.list.addEventListener("dragover", this.onDragOver);
    this.list.addEventListener("dragleave", this.onDragLeave);
    this.list.addEventListener("drop", this.onDrop);
    this.list.addEventListener("dragend", this.onDragEnd);
    this.list.addEventListener("scroll", this.syncScrollButtons);
    this.list.addEventListener("wheel", this.onWheel, { passive: false });
    document.addEventListener("mousedown", this.onDocDown);
    this.resizeObserver = new ResizeObserver(this.syncScrollButtons);
    this.resizeObserver.observe(this.list);
    this.sync();
  }

  destroy(): void {
    this.hideMenu();
    this.picker.close();
    this.resizeObserver.disconnect();
    document.removeEventListener("mousedown", this.onDocDown);
  }

  sync(): void {
    const book = this.workspace.workbook;
    const names = book.sheets.map(({ name }) => name);
    const visible = book.visibleSheetIndices();
    const hidden = book.sheets.flatMap((sheet, index) => sheet.visibility === "hidden" ? [index] : []);
    const editable = this.workspace.canChangeSheetTabs();
    if (book.activeIndex === this.activeIndex && editable === this.editable &&
      names.length === this.names.length && names.every((name, index) => name === this.names[index]) &&
      sameIndices(visible, this.visibleIndices) && sameIndices(hidden, this.hiddenIndices)) return;
    this.hideMenu();
    this.names = names;
    this.visibleIndices = visible;
    this.hiddenIndices = hidden;
    this.activeIndex = book.activeIndex;
    this.editable = editable;
    this.addBtn.disabled = !editable;
    this.renderTabs();
    this.picker.sync();
  }

  private renderTabs(): void {
    const buttons = Array.from(this.list.querySelectorAll<HTMLButtonElement>(":scope > .ho-sheet-tab"));
    const canDrag = this.editable && this.visibleIndices.length > 1;
    this.visibleIndices.forEach((index, position) => {
      const name = this.names[index];
      const btn = buttons[position] ?? this.createTabButton();
      if (!buttons[position]) {
        this.list.append(btn);
      }
      btn.dataset.sheet = String(index);
      btn.draggable = canDrag;
      btn.title = name;
      btn.classList.toggle("is-on", index === this.activeIndex);
      btn.setAttribute("aria-selected", String(index === this.activeIndex));
      btn.tabIndex = index === this.activeIndex ? 0 : -1;
      if (btn.textContent !== name) {
        btn.textContent = name;
      }
    });
    for (let i = this.visibleIndices.length; i < buttons.length; i += 1) {
      buttons[i].remove();
    }
    requestAnimationFrame(() => {
      this.scrollActiveIntoView();
      this.syncScrollButtons();
    });
  }

  private createTabButton(): HTMLButtonElement {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "ho-sheet-tab";
    btn.setAttribute("role", "tab");
    return btn;
  }

  private onClick = (event: MouseEvent): void => {
    const target = (event.target as HTMLElement).closest<HTMLElement>("[data-sheet], [data-act]");
    if (!target) {
      return;
    }
    if (target.dataset.act === "add") {
      this.workspace.addSheet();
      return;
    }
    if (target.dataset.act === "list") {
      this.picker.toggle();
      return;
    }
    if (target.dataset.act === "scroll-left") {
      this.scrollTabs(-1);
      return;
    }
    if (target.dataset.act === "scroll-right") {
      this.scrollTabs(1);
      return;
    }
    if (target.dataset.sheet) {
      this.workspace.switchSheet(Number(target.dataset.sheet));
      if (event.detail > 0 && !this.workspace.isFormulaEditing()) {
        target.blur();
        this.workspace.focusCapture();
      }
    }
  };

  private onDbl = (event: MouseEvent): void => {
    const button = (event.target as HTMLElement).closest<HTMLButtonElement>("[data-sheet]");
    if (!button || !this.editable) {
      return;
    }
    event.preventDefault();
    this.requestRename(Number(button.dataset.sheet));
  };

  private onContextMenu = (event: MouseEvent): void => {
    const button = (event.target as HTMLElement).closest<HTMLButtonElement>("[data-sheet]");
    if (!button) {
      return;
    }
    event.preventDefault();
    const index = Number(button.dataset.sheet);
    this.showMenu(index, event.clientX, button.getBoundingClientRect().top - 4);
  };

  private onTabKey = (event: KeyboardEvent): void => {
    const button = (event.target as HTMLElement).closest<HTMLButtonElement>("[data-sheet]");
    if (!button || event.altKey || event.ctrlKey || event.metaKey) return;
    const index = Number(button.dataset.sheet);
    const position = this.visibleIndices.indexOf(index);
    let next = index;
    if (event.key === "ArrowLeft") next = this.visibleIndices[position - 1] ?? index;
    else if (event.key === "ArrowRight") next = this.visibleIndices[position + 1] ?? index;
    else if (event.key === "Home") next = this.visibleIndices[0] ?? index;
    else if (event.key === "End") next = this.visibleIndices.at(-1) ?? index;
    else if (event.key === "F2" && !event.shiftKey) {
      if (this.editable) this.requestRename(index);
    } else if (event.key === "ContextMenu" || (event.shiftKey && event.key === "F10")) {
      const rect = button.getBoundingClientRect();
      this.showMenu(index, rect.left, rect.top - 4);
    } else return;
    event.preventDefault();
    event.stopPropagation();
    if (next !== index) this.activateTab(next);
  };

  private activateTab(index: number): void {
    this.workspace.switchSheet(index);
    if (!this.workspace.isFormulaEditing()) this.list.querySelector<HTMLButtonElement>(`[data-sheet="${index}"]`)?.focus({ preventScroll: true });
  }

  private onMenuClick = (event: MouseEvent): void => {
    const button = (event.target as HTMLElement).closest<HTMLButtonElement>("[data-act]");
    if (!button || button.disabled) {
      return;
    }
    const index = this.menuIndex;
    this.hideMenu();
    if (index < 0) {
      return;
    }
    if (button.dataset.act === "new-sheet") {
      this.workspace.addSheet();
      return;
    }
    if (button.dataset.act === "rename") {
      this.requestRename(index);
      return;
    }
    if (button.dataset.act === "move-left" || button.dataset.act === "move-right") {
      const delta = button.dataset.act === "move-left" ? -1 : 1;
      const target = this.visibleIndices[this.visibleIndices.indexOf(index) + delta];
      if (target !== undefined) this.workspace.moveSheet(index, target);
      return;
    }
    if (button.dataset.act === "hide") this.workspace.setSheetHidden(index, true);
    if (button.dataset.act === "unhide") this.requestUnhide();
    if (button.dataset.act === "delete") {
      this.deleteSheet(index);
    }
  };

  private onDocDown = (event: MouseEvent): void => {
    if (!this.menu.contains(event.target as Node)) {
      this.hideMenu();
    }
  };

  private onDragStart = (event: DragEvent): void => {
    const button = (event.target as HTMLElement).closest<HTMLButtonElement>("[data-sheet]");
    if (!button?.draggable) {
      event.preventDefault();
      return;
    }
    const index = Number(button.dataset.sheet);
    this.dragFrom = index;
    button.classList.add("is-dragging");
    event.dataTransfer?.setData("text/plain", String(index));
    if (event.dataTransfer) {
      event.dataTransfer.effectAllowed = "move";
    }
  };

  private onDragOver = (event: DragEvent): void => {
    if (this.dragFrom < 0) {
      return;
    }
    const button = (event.target as HTMLElement).closest<HTMLButtonElement>("[data-sheet]");
    if (!button) {
      return;
    }
    event.preventDefault();
    if (event.dataTransfer) {
      event.dataTransfer.dropEffect = "move";
    }
    const after = this.isAfter(button, event.clientX);
    this.clearDropHint();
    button.classList.add(after ? "drop-after" : "drop-before");
  };

  private onDragLeave = (event: DragEvent): void => {
    const related = event.relatedTarget as Node | null;
    if (related && this.list.contains(related)) {
      return;
    }
    this.clearDropHint();
  };

  private onDrop = (event: DragEvent): void => {
    const button = (event.target as HTMLElement).closest<HTMLButtonElement>("[data-sheet]");
    if (!button || this.dragFrom < 0) {
      return;
    }
    event.preventDefault();
    const over = Number(button.dataset.sheet);
    const to = dropSheetIndex(this.dragFrom, over, this.isAfter(button, event.clientX));
    this.workspace.moveSheet(this.dragFrom, to);
    this.finishDrag();
  };

  private onDragEnd = (): void => {
    this.finishDrag();
  };

  private finishDrag(): void {
    this.dragFrom = -1;
    this.clearDropHint();
    for (const btn of Array.from(this.list.querySelectorAll(".is-dragging"))) {
      btn.classList.remove("is-dragging");
    }
  }

  private clearDropHint(): void {
    for (const btn of Array.from(this.list.querySelectorAll(".drop-before, .drop-after"))) {
      btn.classList.remove("drop-before", "drop-after");
    }
  }

  private onWheel = (event: WheelEvent): void => {
    if (event.ctrlKey) {
      return;
    }
    const delta = Math.abs(event.deltaY) > Math.abs(event.deltaX) ? event.deltaY : event.deltaX;
    if (!delta) {
      return;
    }
    event.preventDefault();
    this.list.scrollLeft += delta;
  };

  private scrollTabs(dir: -1 | 1): void {
    const step = Math.max(120, Math.round(this.list.clientWidth * 0.7));
    this.list.scrollBy({ left: dir * step, behavior: "smooth" });
  }

  private scrollActiveIntoView(): void {
    const active = this.list.querySelector<HTMLElement>(".ho-sheet-tab.is-on");
    if (!active) {
      return;
    }
    const parent = this.list.getBoundingClientRect();
    const child = active.getBoundingClientRect();
    if (child.left < parent.left) {
      this.list.scrollLeft += child.left - parent.left - 8;
    } else if (child.right > parent.right) {
      this.list.scrollLeft += child.right - parent.right + 8;
    }
  }

  private syncScrollButtons = (): void => {
    const max = this.list.scrollWidth - this.list.clientWidth;
    const overflow = max > 1;
    this.prevBtn.disabled = !overflow || this.list.scrollLeft <= 1;
    this.nextBtn.disabled = !overflow || this.list.scrollLeft >= max - 1;
  };

  private isAfter(button: HTMLElement, clientX: number): boolean {
    const rect = button.getBoundingClientRect();
    return clientX > rect.left + rect.width / 2;
  }

  private showMenu(index: number, x: number, y: number): void {
    if (this.workspace.isFillLocked()) return;
    this.menuIndex = index;
    const name = this.names[index];
    this.menu.setAttribute("aria-label", t("工作表 {0}", name));
    this.menu.querySelector(".ho-sheet-tab-menu-name")!.textContent = name;
    const position = this.visibleIndices.indexOf(index);
    const count = this.visibleIndices.length;
    const disabled = !this.editable;
    const setDisabled = (action: string, value: boolean) => {
      this.menu.querySelector<HTMLButtonElement>(`[data-act="${action}"]`)!.disabled = value;
    };
    setDisabled("new-sheet", disabled);
    setDisabled("rename", disabled);
    setDisabled("delete", disabled || count <= 1);
    setDisabled("move-left", disabled || position <= 0);
    setDisabled("move-right", disabled || position >= count - 1);
    setDisabled("hide", disabled || count <= 1);
    setDisabled("unhide", disabled || !this.hiddenIndices.length);
    placeContextMenu(this.menu, x, y, this.workspace.overlayHost);
    this.menu.querySelector<HTMLButtonElement>("button:not(:disabled)")?.focus({ preventScroll: true });
    document.addEventListener("keydown", this.onMenuKey, true);
  }

  private hideMenu(): void {
    this.menuIndex = -1;
    this.menu.hidden = true;
    this.menu.remove();
    document.removeEventListener("keydown", this.onMenuKey, true);
  }

  private onMenuKey = (event: KeyboardEvent): void => {
    if (event.key === "Escape" || event.key === "Tab") {
      const index = this.menuIndex;
      this.hideMenu();
      this.list.querySelector<HTMLButtonElement>(`[data-sheet="${index}"]`)?.focus({ preventScroll: true });
      if (event.key === "Escape") {
        event.preventDefault();
        event.stopPropagation();
      }
      return;
    }
    if (!["ArrowDown", "ArrowUp", "Home", "End"].includes(event.key)) return;
    const items = [...this.menu.querySelectorAll<HTMLButtonElement>("button:not(:disabled)")];
    if (!items.length) return;
    event.preventDefault();
    event.stopPropagation();
    const focused = items.indexOf(document.activeElement as HTMLButtonElement);
    const step = event.key === "ArrowUp" ? -1 : 1;
    const next = event.key === "Home" ? 0 : event.key === "End" ? items.length - 1
      : (focused + step + items.length) % items.length;
    items[next].focus({ preventScroll: true });
  };

  private requestRename(index: number): void {
    const current = this.workspace.workbook.sheets[index]?.name ?? "";
    this.workspace.cancelCaptureFocus();
    this.workspace.onRequestRenameSheet?.(index, current);
  }

  private requestUnhide(): void {
    const book = this.workspace.workbook;
    const dialog = document.createElement("dialog");
    dialog.className = "ho-sheet-page-dialog";
    dialog.setAttribute("aria-label", t("取消隐藏工作表"));
    dialog.innerHTML = `<form method="dialog">
      <h2>${t("取消隐藏工作表")}</h2>
      <label>${t("工作表")} <select required></select></label>
      <footer><button type="button" data-cancel>${t("取消")}</button><button type="submit">${t("确定")}</button></footer>
    </form>`;
    const select = dialog.querySelector("select")!;
    for (const index of this.hiddenIndices) select.add(new Option(this.names[index], String(index)));
    dialog.querySelector("form")!.addEventListener("submit", () => {
      if (this.workspace.workbook === book) this.workspace.setSheetHidden(Number(select.value), false);
    });
    dialog.querySelector("[data-cancel]")!.addEventListener("click", () => dialog.close());
    dialog.addEventListener("close", () => dialog.remove(), { once: true });
    this.workspace.overlayHost.append(dialog);
    dialog.showModal();
  }

  private deleteSheet(index: number): void {
    if (this.workspace.workbook.sheets.length <= 1) {
      window.alert(t("至少保留一张工作表"));
      return;
    }
    const name = this.workspace.workbook.sheets[index]?.name ?? t("工作表");
    if (!window.confirm(t("确定删除工作表「{0}」？", name))) {
      return;
    }
    this.workspace.deleteSheet(index);
  }
}

function sameIndices(a: readonly number[], b: readonly number[]): boolean {
  return a.length === b.length && a.every((index, position) => index === b[position]);
}

function menuButton(action: string, label: string, icon: string, shortcut?: string): string {
  return `<button type="button" role="menuitem" tabindex="-1" data-act="${action}">
    ${ribbonOutline(icon)}<span>${label}</span>${shortcut ? `<kbd>${shortcut}</kbd>` : ""}
  </button>`;
}

function createTabArrow(act: "scroll-left" | "scroll-right", left: boolean): HTMLButtonElement {
  const btn = document.createElement("button");
  btn.type = "button";
  btn.className = "ho-sheet-tab-arrow";
  btn.dataset.act = act;
  btn.innerHTML = left
    ? `<svg viewBox="0 0 12 12" width="10" height="10" aria-hidden="true"><path fill="currentColor" d="M7.6 2.2 3.8 6l3.8 3.8-.8.8L2.2 6 6.8 1.4z"/></svg>`
    : `<svg viewBox="0 0 12 12" width="10" height="10" aria-hidden="true"><path fill="currentColor" d="M4.4 2.2 8.2 6l-3.8 3.8.8.8L9.8 6 5.2 1.4z"/></svg>`;
  return btn;
}
