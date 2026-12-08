import { mountLocalized, t } from "../../i18n/locale";
import { BORDER_TOOLS } from "../../model/BorderLines";
import { xy2expr } from "../../shared/alphabet";
import { MAX_SHEET_ZOOM, MIN_SHEET_ZOOM } from "../../shared/sheetZoom";
import { placeContextMenu } from "../contextmenu/placeMenu";
import { ribbonOutline } from "../ribbon/RibbonIcons";
import type { Workspace } from "../workspace/Workspace";
import { openZoomDialog } from "../workspace/ZoomDialog";
import { formatStatNumber, SELECTION_METRICS, selectionStatsForRanges } from "./selectionStats";

const EASTER_EGG_CLICK_GAP_MS = 500;

export class StatusBar {
  readonly el: HTMLElement;
  private readonly modeEl: HTMLButtonElement;
  private readonly rangeEl: HTMLElement;
  private readonly saveEl: HTMLElement;
  private readonly feedbackEl: HTMLElement;
  private readonly settings: HTMLButtonElement;
  private readonly menu: HTMLElement;
  private readonly metrics: HTMLButtonElement[];
  private readonly zoomSlider: HTMLInputElement;
  private readonly zoomOut: HTMLButtonElement;
  private readonly zoomIn: HTMLButtonElement;
  private readonly zoomLevel: HTMLButtonElement;
  private feedbackTimer = 0;
  private statusClicks = 0;
  private lastStatusClick = 0;
  private saveStatus = "";

  constructor(host: HTMLElement, private readonly workspace: Workspace) {
    this.el = host;
    host.classList.add("ho-sheet-statusbar");
    mountLocalized(host, () => {
      host.innerHTML = `
        <div class="ho-sheet-statusbar-left">
          <button type="button" data-status-mode>${t("就绪")}</button>
          <span data-status-range></span>
          <span class="ho-sheet-save-status" data-save-status role="status"></span>
          <span class="ho-sheet-status-feedback" role="status"></span>
        </div>
        <div class="ho-sheet-statusbar-right">
          <div class="ho-sheet-statusbar-stats" data-status-stats>
            ${SELECTION_METRICS.map(({ id }) => `<button type="button" class="ho-sheet-statusbar-stat" data-stat="${id}" hidden></button>`).join("")}
          </div>
          <button type="button" class="ho-sheet-status-settings" title="${t("状态栏统计设置")}" aria-label="${t("状态栏统计设置")}" aria-expanded="false">
            ${ribbonOutline('<path d="M4.5 7h15m-15 5h15m-15 5h15M8 5v4m8 1v4m-6 1v4"/>')}
          </button>
          <div class="ho-sheet-status-zoom" role="group" aria-label="${t("工作表缩放")}">
            <button type="button" data-zoom-out title="${t("缩小工作表")}" aria-label="${t("缩小工作表")}">
              ${ribbonOutline('<path d="M5 12h14"/>')}
            </button>
            <input type="range" min="${MIN_SHEET_ZOOM}" max="${MAX_SHEET_ZOOM}" step="1" aria-label="${t("工作表缩放比例")}" data-zoom-slider>
            <button type="button" data-zoom-in title="${t("放大工作表")}" aria-label="${t("放大工作表")}">
              ${ribbonOutline('<path d="M5 12h14m-7-7v14"/>')}
            </button>
            <button type="button" data-zoom-level title="${t("打开缩放对话框")}"></button>
          </div>
        </div>
      `;
    });
    this.modeEl = host.querySelector("[data-status-mode]")!;
    this.rangeEl = host.querySelector("[data-status-range]")!;
    this.saveEl = host.querySelector("[data-save-status]")!;
    this.feedbackEl = host.querySelector(".ho-sheet-status-feedback")!;
    this.settings = host.querySelector(".ho-sheet-status-settings")!;
    this.metrics = [...host.querySelectorAll<HTMLButtonElement>("[data-stat]")];
    this.zoomSlider = host.querySelector("[data-zoom-slider]")!;
    this.zoomOut = host.querySelector("[data-zoom-out]")!;
    this.zoomIn = host.querySelector("[data-zoom-in]")!;
    this.zoomLevel = host.querySelector("[data-zoom-level]")!;
    this.menu = document.createElement("section");
    this.menu.className = "ho-sheet-contextmenu ho-sheet-status-options";
    mountLocalized(this.menu, () => {
      this.menu.setAttribute("aria-label", t("状态栏统计设置"));
      this.menu.innerHTML = SELECTION_METRICS.map(({ label, visible }) =>
        `<label><input type="checkbox"${visible ? " checked" : ""}> ${t(label)}</label>`).join("");
    });
    this.menu.addEventListener("change", () => this.sync());
    this.modeEl.addEventListener("click", this.onModeClick);
    this.modeEl.addEventListener("pointerleave", this.resetStatusClicks);
    this.modeEl.addEventListener("blur", this.resetStatusClicks);
    this.settings.addEventListener("click", this.toggleSettings);
    host.addEventListener("contextmenu", (event) => {
      event.preventDefault();
      this.openSettings(event.clientX, event.clientY);
    });
    for (const button of this.metrics) button.addEventListener("click", () => void this.copyValue(button));
    this.zoomSlider.addEventListener("input", () => workspace.setSheetZoom(this.zoomSlider.valueAsNumber));
    this.zoomOut.addEventListener("click", () => workspace.setSheetZoom(workspace.sheetZoom() - 10));
    this.zoomIn.addEventListener("click", () => workspace.setSheetZoom(workspace.sheetZoom() + 10));
    this.zoomLevel.addEventListener("click", () => openZoomDialog(workspace));
    this.sync();
  }

  destroy(): void {
    this.closeSettings();
    window.clearTimeout(this.feedbackTimer);
  }

  setSaveStatus(message: string, failed = false): void {
    this.saveStatus = message;
    this.saveEl.textContent = t(message);
    this.saveEl.classList.toggle("is-dirty", failed);
  }

  sync(): void {
    this.saveEl.textContent = t(this.saveStatus);
    const ws = this.workspace;
    const sheet = ws.sheet();
    const zoom = ws.sheetZoom();
    this.zoomSlider.value = String(zoom);
    this.zoomSlider.setAttribute("aria-valuetext", `${zoom}%`);
    this.zoomLevel.textContent = `${zoom}%`;
    this.zoomLevel.setAttribute("aria-label", t("{0}%，打开缩放对话框", zoom));
    this.zoomOut.disabled = zoom <= MIN_SHEET_ZOOM;
    this.zoomIn.disabled = zoom >= MAX_SHEET_ZOOM;
    const { ri, ci } = ws.selection;
    const fillLocked = ws.isFillLocked();
    const readOnly = ws.isReadOnly();
    const sheetLocked = sheet.isCellLocked(ri, ci);
    const locked = sheetLocked || (fillLocked && !ws.canEditCell());
    const editable = !readOnly && !locked && (fillLocked || ws.editControlEnabled()) && sheet.hasEditable(ri, ci);
    const control = editable ? sheet.getCellControl(ri, ci)?.kind : undefined;
    this.modeEl.textContent = readOnly ? t("只读")
      : ws.borderTool ? t(BORDER_TOOLS[ws.borderTool]) : ws.formulaSession?.mode === "point" ? t("输入")
      : ws.editing || ws.formulaSession ? t("编辑")
        : sheetLocked ? t("工作表保护")
          : locked ? t("模版锁定")
          : control === "dropdown" ? t("下拉")
            : control === "switch" ? t("开关") : editable ? t("可编辑") : t("就绪");
    this.modeEl.classList.toggle("is-locked", readOnly || locked);
    this.modeEl.classList.toggle("is-editable", editable);
    this.modeEl.title = readOnly ? t("当前工作簿处于只读模式")
      : ws.borderTool ? t("按 Esc 退出边框工具")
        : sheetLocked ? t("此格由 Excel 工作表保护锁定") : locked ? t("此格由模版锁定，不可修改") : "";
    const ranges = ws.selection.ranges();
    const first = ranges[0];
    const address = first.multiple() ? first.toString() : xy2expr(ci, ri);
    this.rangeEl.textContent = ranges.length > 1 ? t("{0} · {1} 个区域", address, ranges.length) : address;
    this.rangeEl.title = ranges.map((range) => range.toString()).join("、");
    const stats = selectionStatsForRanges(sheet, ranges);
    const fields = this.menu.querySelectorAll<HTMLInputElement>("input");
    SELECTION_METRICS.forEach(({ label, value }, index) => {
      const button = this.metrics[index];
      const numeric = value(stats);
      button.hidden = !fields[index].checked || numeric === undefined || !Number.isFinite(numeric);
      if (button.hidden || numeric === undefined) return;
      const formatted = formatStatNumber(numeric);
      const text = `${t(label)} ${formatted}`;
      if (button.textContent !== text) button.textContent = text;
      button.dataset.value = String(numeric);
      button.title = t("复制{0} {1}", t(label), formatted);
    });
  }

  private resetStatusClicks = (): void => {
    this.statusClicks = 0;
  };

  private onModeClick = (event: MouseEvent): void => {
    if (event.timeStamp - this.lastStatusClick > EASTER_EGG_CLICK_GAP_MS) this.resetStatusClicks();
    this.lastStatusClick = event.timeStamp;
    this.statusClicks += 1;
    if (this.statusClicks !== 5) return;
    this.resetStatusClicks();

    const dialog = document.createElement("dialog");
    dialog.className = "ho-sheet-page-dialog ho-sheet-easter-egg";
    dialog.setAttribute("aria-labelledby", "ho-sheet-easter-egg-title");
    dialog.innerHTML = `
      <form method="dialog">
        <h2 id="ho-sheet-easter-egg-title">${t("你找到了 hump-office Spreadsheet 的彩蛋！")}</h2>
        <p>${t("感谢大家使用 hump-office Spreadsheet，也感谢每一位分享建议和反馈的朋友。")}</p>
        <p>${t("张劲涛（zhangjintao）")}<br>QQ：770932122</p>
        <footer><button type="submit" autofocus>${t("确定")}</button></footer>
      </form>
    `;
    dialog.addEventListener("close", () => dialog.remove(), { once: true });
    this.workspace.overlayHost.append(dialog);
    dialog.showModal();
  };

  private toggleSettings = (): void => {
    if (this.menu.isConnected) {
      this.closeSettings();
      return;
    }
    const rect = this.settings.getBoundingClientRect();
    this.openSettings(rect.right, rect.top - 4);
  };

  private openSettings(x: number, y: number): void {
    this.settings.setAttribute("aria-expanded", "true");
    placeContextMenu(this.menu, x, y, this.workspace.overlayHost);
    this.menu.querySelector("input")?.focus({ preventScroll: true });
    document.addEventListener("pointerdown", this.onPointerDown);
    document.addEventListener("keydown", this.onKeyDown, true);
  }

  private closeSettings(): void {
    this.menu.remove();
    this.settings.setAttribute("aria-expanded", "false");
    document.removeEventListener("pointerdown", this.onPointerDown);
    document.removeEventListener("keydown", this.onKeyDown, true);
  }

  private onPointerDown = (event: PointerEvent): void => {
    if (event.target instanceof Node && !this.menu.contains(event.target) && !this.settings.contains(event.target)) {
      this.closeSettings();
    }
  };

  private onKeyDown = (event: KeyboardEvent): void => {
    if (event.key !== "Escape" || !this.workspace.ownsInteraction(event.target)) return;
    event.preventDefault();
    event.stopPropagation();
    this.closeSettings();
    this.settings.focus({ preventScroll: true });
  };

  private async copyValue(button: HTMLButtonElement): Promise<void> {
    const value = button.dataset.value;
    if (!value) return;
    try {
      await navigator.clipboard.writeText(value);
      this.feedbackEl.textContent = t("已复制");
    } catch {
      this.feedbackEl.textContent = t("复制失败");
    }
    window.clearTimeout(this.feedbackTimer);
    this.feedbackTimer = window.setTimeout(() => { this.feedbackEl.textContent = ""; }, 1800);
  }
}
