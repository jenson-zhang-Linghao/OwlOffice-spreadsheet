import { mountLocalized, t } from "../i18n/locale";
import type { PageLayoutPatch } from "../model/PageLayout";
import type { Sheet } from "../model/Sheet";
import type { ChartSheetLookup } from "../model/SheetChart";
import { Draw } from "../render/Draw";
import { paginateSheet } from "./PrintPaginator";
import { PrintPainter } from "./PrintPainter";
import { MAX_PRINT_PAGES, PAPER_NAMES, type Orientation, type PaperName, PrintSetup } from "./PrintSetup";

export class PrintPreview {
  readonly el: HTMLElement;
  private setup = new PrintSetup();
  private readonly painter: PrintPainter;
  private readonly pagesEl: HTMLElement;
  private readonly countEl: HTMLElement;
  private canvases: HTMLCanvasElement[] = [];
  private sheet: Sheet | undefined;
  private onSetupChange?: (patch: PageLayoutPatch) => void;

  constructor(findSheet?: ChartSheetLookup, private readonly overlayHost = document.body) {
    this.painter = new PrintPainter(findSheet);
    this.el = document.createElement("div");
    this.el.className = "ho-sheet-print";
    this.el.hidden = true;
    mountLocalized(this.el, () => {
      this.el.innerHTML = `
        <div class="ho-sheet-print-bar">
          <div class="ho-sheet-print-title">${t("打印设置")}</div>
          <div class="ho-sheet-print-count" data-print-count></div>
          <div class="ho-sheet-print-actions">
            <button type="button" data-print-act="cancel">${t("取消")}</button>
            <button type="button" data-print-act="print" class="is-primary">${t("打印")}</button>
          </div>
        </div>
        <div class="ho-sheet-print-body">
          <div class="ho-sheet-print-pages" data-print-pages></div>
          <form class="ho-sheet-print-sider">
            <label>${t("纸张")}
              <select data-print-field="name">${PAPER_NAMES.map((name) => `<option value="${name}">${name}</option>`).join("")}</select>
            </label>
            <label>${t("方向")}
              <select data-print-field="orientation">
                <option value="landscape">${t("横向")}</option>
                <option value="portrait">${t("纵向")}</option>
              </select>
            </label>
            <label>${t("缩放百分比")}
              <input data-print-field="scale" type="number" min="10" max="400" step="1" />
            </label>
            <label>${t("适合页宽（0 为自动）")}
              <input data-print-field="fitWidth" type="number" min="0" max="99" step="1" />
            </label>
            <label>${t("适合页高（0 为自动）")}
              <input data-print-field="fitHeight" type="number" min="0" max="99" step="1" />
            </label>
            <label class="ho-sheet-print-check"><input data-print-field="printGridLines" type="checkbox" /> ${t("打印网格线")}</label>
            <label class="ho-sheet-print-check"><input data-print-field="printHeadings" type="checkbox" /> ${t("打印行号和列标")}</label>
            <p data-print-area></p>
          </form>
        </div>
      `;
    });
    this.pagesEl = this.el.querySelector("[data-print-pages]")!;
    this.countEl = this.el.querySelector("[data-print-count]")!;
    this.el.addEventListener("click", this.onClick);
    this.el.addEventListener("change", this.onChange);
    window.addEventListener("keydown", this.onKey);
    this.syncForm();
  }

  isOpen(): boolean {
    return !this.el.hidden;
  }

  open(sheet: Sheet, onSetupChange?: (patch: PageLayoutPatch) => void): void {
    this.sheet = sheet;
    this.onSetupChange = onSetupChange;
    this.el.hidden = false;
    this.overlayHost.append(this.el);
    this.refresh();
  }

  refresh(): void {
    if (!this.sheet || !this.isOpen()) return;
    this.setup = new PrintSetup(this.sheet.pageLayout);
    this.syncForm();
    this.render();
  }

  destroy(): void {
    this.close();
    window.removeEventListener("keydown", this.onKey);
  }

  close(): void {
    this.el.hidden = true;
    this.el.remove();
    this.sheet = undefined;
    this.onSetupChange = undefined;
    this.canvases = [];
    this.pagesEl.replaceChildren();
  }

  print(): void {
    if (!this.canvases.length) {
      this.render();
    }
    const { setup } = this;
    const iframe = document.createElement("iframe");
    iframe.setAttribute("name", "ho-sheet-print-frame");
    iframe.style.position = "fixed";
    iframe.style.right = "0";
    iframe.style.bottom = "0";
    iframe.style.width = "0";
    iframe.style.height = "0";
    iframe.style.border = "0";
    this.overlayHost.querySelector("iframe[name=ho-sheet-print-frame]")?.remove();
    this.overlayHost.append(iframe);
    const doc = iframe.contentDocument;
    const win = iframe.contentWindow;
    if (!doc || !win) {
      return;
    }
    doc.title = t("打印");
    doc.head.innerHTML = `<style>
      @page { size: ${setup.cssWidth}px ${setup.cssHeight}px; margin: 0; }
      html, body { margin: 0; }
      img { display: block; width: ${setup.cssWidth}px; height: ${setup.cssHeight}px; page-break-after: always; }
      img:last-child { page-break-after: auto; }
    </style>`;
    const images = this.canvases.map((canvas) => {
      const img = doc.createElement("img");
      img.width = setup.cssWidth;
      img.height = setup.cssHeight;
      img.src = canvas.toDataURL("image/png");
      doc.body.append(img);
      return img;
    });
    void Promise.allSettled(images.map((image) => image.decode())).then(() => { if (iframe.isConnected) win.print(); });
  }

  private render(): void {
    if (!this.sheet) {
      return;
    }
    const pages = paginateSheet(this.sheet, this.setup);
    const scale = Math.round((pages[0]?.scale ?? this.setup.scale) * 100);
    this.countEl.textContent = t("{0}{1} 页 · {2}%", pages.length === MAX_PRINT_PAGES ? t("最多 ") : t("共 "), pages.length, scale);
    this.pagesEl.replaceChildren();
    this.canvases = [];
    for (const page of pages) {
      const card = document.createElement("div");
      card.className = "ho-sheet-print-card";
      const canvas = document.createElement("canvas");
      const draw = new Draw(canvas);
      draw.resize(this.setup.cssWidth, this.setup.cssHeight);
      this.painter.paint(draw, this.sheet, page, this.setup);
      card.append(canvas);
      this.pagesEl.append(card);
      this.canvases.push(canvas);
    }
  }

  private syncForm(): void {
    this.field<HTMLSelectElement>("name").value = this.setup.name;
    this.field<HTMLSelectElement>("orientation").value = this.setup.orientation;
    const { layout } = this.setup;
    const scale = this.field<HTMLInputElement>("scale");
    scale.value = String(Math.round(layout.scale * 100));
    scale.disabled = layout.fitWidth > 0 || layout.fitHeight > 0;
    this.field<HTMLInputElement>("fitWidth").value = String(layout.fitWidth);
    this.field<HTMLInputElement>("fitHeight").value = String(layout.fitHeight);
    this.field<HTMLInputElement>("printGridLines").checked = layout.printGridLines;
    this.field<HTMLInputElement>("printHeadings").checked = layout.printHeadings;
    this.el.querySelector("[data-print-area]")!.textContent =
      layout.printAreas.length ? t("打印区域 {0}", layout.printAreas.join("、")) : t("打印区域 使用范围");
  }

  private field<T extends HTMLElement>(name: string): T {
    return this.el.querySelector<T>(`[data-print-field=${name}]`)!;
  }

  private onKey = (event: KeyboardEvent): void => {
    if (!this.isOpen() || event.key !== "Escape") {
      return;
    }
    event.preventDefault();
    this.close();
  };

  private onClick = (event: Event): void => {
    const button = (event.target as HTMLElement).closest<HTMLElement>("[data-print-act]");
    if (button?.dataset.printAct === "cancel") {
      this.close();
    } else if (button?.dataset.printAct === "print") {
      this.print();
    }
  };

  private onChange = (event: Event): void => {
    const field = (event.target as HTMLElement).closest<HTMLInputElement | HTMLSelectElement>("[data-print-field]");
    if (!field?.dataset.printField) {
      return;
    }
    const key = field.dataset.printField;
    let patch: PageLayoutPatch;
    if (key === "name") {
      patch = { paper: field.value as PaperName };
    } else if (key === "orientation") {
      patch = { orientation: field.value as Orientation };
    } else if (key === "scale") {
      patch = { scale: (Number(field.value) || 100) / 100, fitWidth: 0, fitHeight: 0 };
    } else if (key === "fitWidth" || key === "fitHeight") {
      patch = { [key]: Number(field.value) || 0 };
    } else if (key === "printGridLines" || key === "printHeadings") {
      patch = { [key]: (field as HTMLInputElement).checked };
    } else {
      return;
    }
    if (this.onSetupChange) this.onSetupChange(patch);
    else if (this.sheet) {
      this.setup = new PrintSetup({ ...this.setup.layout, ...patch });
      this.syncForm();
      this.render();
    }
  };
}
