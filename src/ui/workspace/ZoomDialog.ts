import { t } from "../../i18n/locale";
import { MAX_SHEET_ZOOM, MIN_SHEET_ZOOM } from "../../shared/sheetZoom";
import type { Workspace } from "./Workspace";

const presets = [200, 100, 75, 50, 25];

export function openZoomDialog(workspace: Workspace): void {
  const dialog = document.createElement("dialog");
  const sheet = workspace.sheet();
  const zoom = workspace.sheetZoom();
  dialog.className = "ho-sheet-page-dialog ho-sheet-zoom-dialog";
  dialog.setAttribute("aria-label", t("缩放"));
  dialog.innerHTML = `
    <form novalidate>
      <h2>${t("缩放")}</h2>
      <fieldset>
        <legend>${t("缩放比例")}</legend>
        ${presets.map((percent) => `
          <label><input type="radio" name="mode" value="${percent}"${percent === zoom ? " checked" : ""}> ${percent}%</label>
        `).join("")}
        <label><input type="radio" name="mode" value="selection"> ${t("缩放到所选比例")}</label>
        <div class="ho-sheet-zoom-custom">
          <label><input type="radio" name="mode" value="custom"${presets.includes(zoom) ? "" : " checked"}> ${t("自定义")}</label>
          <input type="number" name="percent" min="${MIN_SHEET_ZOOM}" max="${MAX_SHEET_ZOOM}" step="1" value="${zoom}" aria-label="${t("自定义缩放比例")}"> %
        </div>
      </fieldset>
      <p class="ho-sheet-page-error" role="status"></p>
      <footer><button type="button" data-cancel>${t("取消")}</button><button type="submit">${t("确定")}</button></footer>
    </form>
  `;
  const form = dialog.querySelector("form")!;
  const custom = form.querySelector<HTMLInputElement>('input[name="percent"]')!;
  const customMode = form.querySelector<HTMLInputElement>('[value="custom"]')!;
  const error = form.querySelector(".ho-sheet-page-error")!;
  custom.addEventListener("focus", () => { customMode.checked = true; });
  form.addEventListener("input", () => {
    error.textContent = "";
    custom.removeAttribute("aria-invalid");
  });
  form.addEventListener("submit", (event) => {
    event.preventDefault();
    if (workspace.sheet() !== sheet) {
      dialog.close();
      return;
    }
    const mode = form.querySelector<HTMLInputElement>('[name="mode"]:checked')?.value;
    if (mode === "selection") {
      workspace.zoomToSelection();
    } else if (mode === "custom") {
      if (!custom.value || !custom.validity.valid) {
        error.textContent = t("请输入 {0} 到 {1} 之间的整数。", MIN_SHEET_ZOOM, MAX_SHEET_ZOOM);
        custom.setAttribute("aria-invalid", "true");
        custom.focus();
        return;
      }
      workspace.setSheetZoom(custom.valueAsNumber);
    } else if (mode) {
      workspace.setSheetZoom(Number(mode));
    }
    dialog.close();
  });
  dialog.querySelector("[data-cancel]")!.addEventListener("click", () => dialog.close());
  dialog.addEventListener("close", () => dialog.remove(), { once: true });
  workspace.overlayHost.append(dialog);
  dialog.showModal();
}
