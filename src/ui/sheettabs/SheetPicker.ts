import { mountLocalized, t } from "../../i18n/locale";
import { placeContextMenu } from "../contextmenu/placeMenu";
import type { Workbook } from "../../model/Workbook";

export class SheetPicker {
  private readonly panel = document.createElement("section");
  private readonly search: HTMLInputElement;
  private readonly results: HTMLElement;

  constructor(
    private readonly button: HTMLButtonElement,
    private readonly workbook: () => Workbook,
    private readonly select: (index: number) => void,
    private readonly overlayHost = document.body,
  ) {
    this.panel.className = "ho-sheet-contextmenu ho-sheet-sheet-picker";
    mountLocalized(this.panel, () => {
      this.panel.setAttribute("aria-label", t("切换工作表"));
      this.panel.innerHTML = `
        <input type="search" aria-label="${t("搜索工作表")}" placeholder="${t("搜索工作表")}" autocomplete="off">
        <div class="ho-sheet-sheet-results"></div>
      `;
    });
    this.search = this.panel.querySelector("input")!;
    this.results = this.panel.querySelector(".ho-sheet-sheet-results")!;
    this.search.addEventListener("input", this.sync);
    this.results.addEventListener("click", (event) => {
      const item = (event.target as HTMLElement).closest<HTMLButtonElement>("button");
      if (!item) return;
      this.close(true);
      this.select(Number(item.dataset.sheetIndex));
    });
  }

  toggle(): void {
    if (this.panel.isConnected) {
      this.close();
      return;
    }
    this.search.value = "";
    const rect = this.button.getBoundingClientRect();
    this.button.setAttribute("aria-expanded", "true");
    this.overlayHost.append(this.panel);
    this.sync();
    placeContextMenu(this.panel, rect.left, rect.top - 3, this.overlayHost);
    this.search.focus({ preventScroll: true });
    document.addEventListener("pointerdown", this.onPointerDown);
    document.addEventListener("keydown", this.onKeyDown, true);
  }

  sync = (): void => {
    if (!this.panel.isConnected) return;
    const book = this.workbook();
    const query = this.search.value.trim().toLowerCase();
    const items = book.sheets.flatMap((sheet, index) => {
      if (sheet.visibility !== "visible" || !sheet.name.toLowerCase().includes(query)) return [];
      const item = document.createElement("button");
      item.type = "button";
      item.dataset.sheetIndex = String(index);
      item.textContent = sheet.name;
      item.title = sheet.name;
      if (index === book.activeIndex) item.setAttribute("aria-current", "true");
      return [item];
    });
    this.results.replaceChildren(...items);
    if (!items.length) this.results.textContent = t("没有匹配的工作表");
    this.results.classList.toggle("is-empty", !items.length);
  };

  close(restoreFocus = false): void {
    this.panel.remove();
    this.button.setAttribute("aria-expanded", "false");
    document.removeEventListener("pointerdown", this.onPointerDown);
    document.removeEventListener("keydown", this.onKeyDown, true);
    if (restoreFocus) this.button.focus({ preventScroll: true });
  }

  private onPointerDown = (event: PointerEvent): void => {
    if (event.target instanceof Node && !this.panel.contains(event.target) && !this.button.contains(event.target)) this.close();
  };

  private onKeyDown = (event: KeyboardEvent): void => {
    if (!(event.target instanceof Node) || !this.panel.contains(event.target) || event.isComposing) return;
    if (event.key === "Escape") {
      event.preventDefault();
      event.stopPropagation();
      this.close(true);
      return;
    }
    const items = Array.from(this.results.querySelectorAll("button"));
    if (!items.length) return;
    if (event.key === "Enter" && event.target === this.search) {
      event.preventDefault();
      items.find((item) => item.hasAttribute("aria-current"))?.click();
      if (this.panel.isConnected) items[0].click();
    } else if (event.key === "ArrowDown" || event.key === "ArrowUp") {
      event.preventDefault();
      event.stopPropagation();
      const current = items.indexOf(document.activeElement as HTMLButtonElement);
      if (event.key === "ArrowUp" && current === 0) this.search.focus();
      else items[Math.max(0, Math.min(items.length - 1, current + (event.key === "ArrowDown" ? 1 : -1)))].focus();
    }
  };
}
