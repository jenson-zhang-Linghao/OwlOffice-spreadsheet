import { MAX_SHEET_ZOOM, MIN_SHEET_ZOOM } from "../../shared/sheetZoom";
import type { Workspace } from "./Workspace";

const presets = [200, 100, 75, 50, 25];

export function openZoomDialog(workspace: Workspace): void {
  const dialog = document.createElement("dialog");
  const sheet = workspace.sheet();
  const zoom = workspace.sheetZoom();
  dialog.className = "ho-sheet-page-dialog ho-sheet-zoom-dialog";
  dialog.setAttribute("aria-label", "缩放");
  dialog.innerHTML = `
    <form novalidate>
      <h2>缩放</h2>
      <fieldset>
        <legend>缩放比例</legend>
        ${presets.map((percent) => `
          <label><input type="radio" name="mode" value="${percent}"${percent === zoom ? " checked" : ""}> ${percent}%</label>
        `).join("")}
        <label><input type="radio" name="mode" value="selection"> 缩放到所选比例</label>
        <div class="ho-sheet-zoom-custom">
          <label><input type="radio" name="mode" value="custom"${presets.includes(zoom) ? "" : " checked"}> 自定义</label>
          <input type="number" name="percent" min="${MIN_SHEET_ZOOM}" max="${MAX_SHEET_ZOOM}" step="1" value="${zoom}" aria-label="自定义缩放比例"> %
        </div>
      </fieldset>
      <p class="ho-sheet-page-error" role="status"></p>
      <footer><button type="button" data-cancel>取消</button><button type="submit">确定</button></footer>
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
        error.textContent = `请输入 ${MIN_SHEET_ZOOM} 到 ${MAX_SHEET_ZOOM} 之间的整数。`;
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
  document.body.append(dialog);
  dialog.showModal();
}
