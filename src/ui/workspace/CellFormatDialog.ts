import { t } from "../../i18n/locale";
import type { Align, CellStyle, FontStyle, VAlign } from "../../model/CellStyle";
import { NUMBER_FORMATS, formatCellValue } from "../../model/NumberFormat";
import { fontSelectMarkup } from "../ribbon/Fonts";
import { normalizeHex } from "../ribbon/ColorPalette";
import type { Workspace } from "./Workspace";
import { borderPanelMarkup, setupBorderPanel } from "./BorderPanel";

const sections = [
  ["number", "数字"],
  ["alignment", "对齐"],
  ["font", "字体"],
  ["border", "边框"],
  ["fill", "填充"],
] as const;

export function openCellFormatDialog(workspace: Workspace, initialTab = "number"): void {
  workspace.formulaBarCommit?.();
  workspace.commitEdit("none");
  const sheet = workspace.sheet();
  const { ri, ci } = workspace.selection;
  const ranges = workspace.selection.ranges().map((range) => range.clone());
  const raw = sheet.rawStyle(ri, ci);
  const style = sheet.getCellStyle(ri, ci);
  const cell = sheet.getCell(ri, ci);
  const dialog = document.createElement("dialog");
  dialog.className = "ho-sheet-page-dialog ho-sheet-cell-format";
  dialog.setAttribute("aria-labelledby", "cell-format-title");
  dialog.innerHTML = `
    <form novalidate>
      <h2 id="cell-format-title">${t("设置单元格格式")}</h2>
      <div class="ho-sheet-cell-format-tabs" role="tablist" aria-label="${t("格式类别")}">
        ${sections.map(([id, label]) =>
          `<button type="button" id="cell-format-tab-${id}" data-format-tab="${id}" role="tab" aria-controls="cell-format-panel-${id}">${t(label)}</button>`).join("")}
      </div>
      ${panel("number", `
        <label>${t("类别")}<select name="preset">
          ${NUMBER_FORMATS.map(({ id, label }) => `<option value="${id}">${t(label)}</option>`).join("")}
          <option value="custom">${t("自定义")}</option>
        </select></label>
        <label data-custom-format>${t("类型")}<input name="numFmt" type="text" maxlength="255" autocomplete="off"></label>
        <div class="ho-sheet-cell-format-sample"><span>${t("示例")}</span><output></output></div>
      `)}
      ${panel("alignment", `
        <label>${t("水平对齐")}<select name="align"><option value="">${t("常规")}</option><option value="left">${t("靠左")}</option><option value="center">${t("居中")}</option><option value="right">${t("靠右")}</option></select></label>
        <label>${t("垂直对齐")}<select name="valign"><option value="top">${t("靠上")}</option><option value="middle">${t("居中")}</option><option value="bottom">${t("靠下")}</option></select></label>
        <label><input name="textwrap" type="checkbox"> ${t("自动换行")}</label>
      `)}
      ${panel("font", `
        <label>${t("字体")}<select name="fontName">${fontSelectMarkup(style.font?.name)}</select></label>
        <label>${t("字号")}<input name="fontSize" type="number" min="1" max="409" step="0.5"></label>
        <label>${t("文字颜色")}<input name="color" type="color"></label>
        <div class="ho-sheet-cell-format-options">
          <label><input name="bold" type="checkbox"> ${t("加粗")}</label>
          <label><input name="italic" type="checkbox"> ${t("倾斜")}</label>
          <label><input name="strike" type="checkbox"> ${t("删除线")}</label>
        </div>
        <label>${t("下划线")}<select name="underline"><option value="">${t("无")}</option><option value="single">${t("单线")}</option><option value="double">${t("双线")}</option></select></label>
      `)}
      ${panel("fill", `
        <label><input name="fillEnabled" type="checkbox"> ${t("填充颜色")}</label>
        <label>${t("背景颜色")}<input name="bgcolor" type="color" aria-label="${t("背景颜色")}"></label>
      `)}
      ${panel("border", borderPanelMarkup())}
      <p class="ho-sheet-page-error" role="alert" hidden></p>
      <footer><button type="button" data-cancel>${t("取消")}</button><button type="submit">${t("确定")}</button></footer>
    </form>
  `;
  const form = dialog.querySelector("form")!;
  const select = (name: string) => form.querySelector<HTMLSelectElement>(`select[name="${name}"]`)!;
  const input = (name: string) => form.querySelector<HTMLInputElement>(`input[name="${name}"]`)!;
  const feedback = form.querySelector<HTMLElement>(".ho-sheet-page-error")!;
  const changed = new Set<string>();
  const borders = setupBorderPanel(form, sheet, ranges[0], workspace.borderStroke());
  const code = input("numFmt");
  code.value = style.numFmt ?? "General";
  const preset = select("preset");
  preset.value = NUMBER_FORMATS.find((entry) => entry.code === code.value)?.id ?? "custom";
  select("align").value = raw.align ?? "";
  select("valign").value = style.valign ?? "middle";
  select("fontName").value = style.font?.name ?? "Arial";
  input("fontSize").value = String(style.font?.size ?? 10);
  input("color").value = normalizeHex(style.color) || "#0a0a0a";
  input("bgcolor").value = normalizeHex(style.bgcolor) || "#ffffff";
  input("fillEnabled").checked = !!raw.bgcolor && raw.bgcolor !== "none";
  input("textwrap").checked = !!style.textwrap;
  input("bold").checked = !!style.font?.bold;
  input("italic").checked = !!style.font?.italic;
  input("strike").checked = !!style.strike;
  select("underline").value = style.underline === "double" ? "double" : style.underline ? "single" : "";

  const tabs = [...form.querySelectorAll<HTMLButtonElement>("[data-format-tab]")];
  const showTab = (id: string) => {
    for (const tab of tabs) {
      const active = tab.dataset.formatTab === id;
      tab.tabIndex = active ? 0 : -1;
      tab.setAttribute("aria-selected", String(active));
    }
    for (const pane of form.querySelectorAll<HTMLElement>("[role=tabpanel]")) {
      pane.hidden = pane.id !== `cell-format-panel-${id}`;
    }
  };
  for (const [index, tab] of tabs.entries()) {
    tab.addEventListener("click", () => showTab(tab.dataset.formatTab!));
    tab.addEventListener("keydown", (event) => {
      if (!["ArrowLeft", "ArrowRight", "Home", "End"].includes(event.key)) return;
      event.preventDefault();
      const next = event.key === "Home" ? 0 : event.key === "End" ? tabs.length - 1
        : (index + (event.key === "ArrowLeft" ? -1 : 1) + tabs.length) % tabs.length;
      tabs[next].click();
      tabs[next].focus();
    });
  }
  showTab(initialTab);
  const refreshPreview = () => {
    form.querySelector<HTMLElement>("[data-custom-format]")!.hidden = preset.value !== "custom";
    form.querySelector("output")!.textContent = formatCellValue(cell?.value ?? cell?.text ?? 1234.56, code.value);
    input("bgcolor").disabled = !input("fillEnabled").checked;
  };
  refreshPreview();
  form.addEventListener("input", (event) => {
    const target = event.target;
    if (!(target instanceof HTMLInputElement || target instanceof HTMLSelectElement)) return;
    changed.add(target.name);
    if (target === preset) {
      code.value = NUMBER_FORMATS.find(({ id }) => id === preset.value)?.code ?? code.value;
      changed.add("numFmt");
    }
    feedback.hidden = true;
    refreshPreview();
  });

  form.addEventListener("submit", (event) => {
    event.preventDefault();
    const selected = workspace.selection.ranges();
    if (workspace.sheet() !== sheet || selected.length !== ranges.length ||
      !selected.every((range, index) => range.equals(ranges[index]))) {
      dialog.close();
      return;
    }
    const patch: CellStyle = {};
    const font: FontStyle = {};
    if (changed.has("numFmt")) patch.numFmt = code.value.trim() || "General";
    if (changed.has("align")) patch.align = (select("align").value || undefined) as Align | undefined;
    if (changed.has("valign")) patch.valign = select("valign").value as VAlign;
    if (changed.has("textwrap")) patch.textwrap = input("textwrap").checked;
    if (changed.has("fontName")) font.name = select("fontName").value;
    if (changed.has("fontSize")) {
      const size = input("fontSize");
      if (!size.value || !size.validity.valid) {
        feedback.textContent = t("字号应为 1 到 409，支持半磅。");
        feedback.hidden = false;
        showTab("font");
        size.focus();
        return;
      }
      font.size = size.valueAsNumber;
    }
    if (changed.has("bold")) font.bold = input("bold").checked;
    if (changed.has("italic")) font.italic = input("italic").checked;
    if (changed.has("strike")) patch.strike = input("strike").checked;
    if (changed.has("underline")) patch.underline = select("underline").value === "double" ? "double" : !!select("underline").value;
    if (changed.has("color")) patch.color = input("color").value;
    if (changed.has("fillEnabled") || changed.has("bgcolor")) {
      patch.bgcolor = input("fillEnabled").checked ? input("bgcolor").value : undefined;
    }
    if (Object.keys(font).length) patch.font = font;
    dialog.close();
    workspace.applyBorderFormat(patch, borders);
  });
  form.querySelector("[data-cancel]")!.addEventListener("click", () => dialog.close());
  dialog.addEventListener("close", () => {
    dialog.remove();
    workspace.focusCapture();
  }, { once: true });
  workspace.overlayHost.append(dialog);
  dialog.showModal();
  if (initialTab === "border") select("borderLine").focus();
  else preset.focus();
}

function panel(id: string, controls: string): string {
  return `<div class="ho-sheet-cell-format-panel" role="tabpanel" id="cell-format-panel-${id}" aria-labelledby="cell-format-tab-${id}">${controls}</div>`;
}
