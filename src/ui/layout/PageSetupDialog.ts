import { t } from "../../i18n/locale";
import { formatRepeatBand, PAPERS, parsePrintArea, parseRepeatBand, type PageLayout, type PageLayoutPatch } from "../../model/PageLayout";
import type { Sheet } from "../../model/Sheet";

const CM_TO_PX = 96 / 2.54;
const MARGIN_FIELDS = [
  { side: "top", label: "上" }, { side: "bottom", label: "下" },
  { side: "left", label: "左" }, { side: "right", label: "右" },
] as const;

export class PageSetupDialog {
  private dialog?: HTMLDialogElement;

  constructor(private readonly overlayHost = document.body) {}

  open(sheet: Sheet, focus: "paper" | "top" | "repeatRows", apply: (patch: PageLayoutPatch) => void): void {
    this.close();
    const dialog = document.createElement("dialog");
    this.dialog = dialog;
    dialog.className = "ho-sheet-page-dialog";
    dialog.setAttribute("aria-label", t("页面设置"));
    dialog.innerHTML = `
      <form>
        <h2>${t("页面设置")}</h2>
        <div class="ho-sheet-page-setup-fields">
          <fieldset><legend>${t("纸张与缩放")}</legend>
            <label>${t("纸张")} <select name="paper">${PAPERS.map(({ id }) => `<option>${id}</option>`).join("")}</select></label>
            <label>${t("方向")} <select name="orientation"><option value="portrait">${t("纵向")}</option><option value="landscape">${t("横向")}</option></select></label>
            <label>${t("缩放 (%)")} <input name="scale" type="number" min="10" max="400" step="1"></label>
            <label>${t("适合页宽")} <input name="fitWidth" type="number" min="0" max="99" step="1"></label>
            <label>${t("适合页高")} <input name="fitHeight" type="number" min="0" max="99" step="1"></label>
            <p>${t("页宽或页高填 0 表示自动。")}</p>
          </fieldset>
          <fieldset><legend>${t("页边距（厘米）")}</legend>
            ${MARGIN_FIELDS.map(({ side, label }) => `<label>${t(label)} <input name="${side}" type="number" min="0" step="0.01" required></label>`).join("")}
          </fieldset>
          <fieldset><legend>${t("打印范围与标题")}</legend>
            <label>${t("打印区域")} <input name="areas" placeholder="A1:G20" autocomplete="off"></label>
            <label>${t("顶端标题行")} <input name="repeatRows" placeholder="1:2" autocomplete="off"></label>
            <label>${t("左侧标题列")} <input name="repeatColumns" placeholder="A:B" autocomplete="off"></label>
            <label class="ho-sheet-page-check"><input name="printGridLines" type="checkbox"> ${t("打印网格线")}</label>
            <label class="ho-sheet-page-check"><input name="printHeadings" type="checkbox"> ${t("打印行号和列标")}</label>
          </fieldset>
        </div>
        <p class="ho-sheet-page-error" role="status" aria-live="polite"></p>
        <footer><button type="button" data-cancel>${t("取消")}</button><button type="submit">${t("应用")}</button></footer>
      </form>`;
    this.overlayHost.append(dialog);

    const form = dialog.querySelector<HTMLFormElement>("form")!;
    const field = (name: string) => form.elements.namedItem(name) as HTMLInputElement | HTMLSelectElement;
    const input = (name: string) => field(name) as HTMLInputElement;
    const layout = sheet.pageLayout;
    field("paper").value = layout.paper;
    field("orientation").value = layout.orientation;
    field("scale").value = String(Math.round(layout.scale * 100));
    field("fitWidth").value = String(layout.fitWidth);
    field("fitHeight").value = String(layout.fitHeight);
    field("areas").value = layout.printAreas.join(", ");
    field("repeatRows").value = formatRepeatBand(layout.repeatRows, "row");
    field("repeatColumns").value = formatRepeatBand(layout.repeatColumns, "column");
    input("printGridLines").checked = layout.printGridLines;
    input("printHeadings").checked = layout.printHeadings;
    for (const { side } of MARGIN_FIELDS) field(side).value = (layout.margins[side] / CM_TO_PX).toFixed(2);
    const syncScale = () => { input("scale").disabled = Number(field("fitWidth").value) > 0 || Number(field("fitHeight").value) > 0; };
    form.addEventListener("input", syncScale);
    syncScale();

    form.addEventListener("submit", (event) => {
      event.preventDefault();
      const error = form.querySelector<HTMLElement>(".ho-sheet-page-error")!;
      const areas = field("areas").value.split(/[,，、]/).map((ref) => ref.trim()).filter(Boolean).map(parsePrintArea);
      if (areas.some((range) => !range || range.eri >= sheet.rows.len || range.eci >= sheet.cols.len)) {
        error.textContent = t("请输入当前工作表内的打印区域，例如 A1:G20。");
        field("areas").focus();
        return;
      }
      const rawRows = field("repeatRows").value.trim();
      const rawColumns = field("repeatColumns").value.trim();
      const repeatRows = parseRepeatBand(rawRows, "row");
      const repeatColumns = parseRepeatBand(rawColumns, "column");
      if ((rawRows && (!repeatRows || repeatRows[1] >= sheet.rows.len))
        || (rawColumns && (!repeatColumns || repeatColumns[1] >= sheet.cols.len))) {
        error.textContent = t("标题行可填写 1:2，标题列可填写 A:B。");
        return;
      }
      const margins = { ...layout.margins };
      for (const { side } of MARGIN_FIELDS) margins[side] = Math.round(Number(field(side).value) * CM_TO_PX);
      apply({
        paper: field("paper").value as PageLayout["paper"],
        orientation: field("orientation").value as PageLayout["orientation"],
        margins, repeatRows, repeatColumns, printAreas: areas.map((range) => range!.toString()),
        scale: Number(field("scale").value) / 100,
        fitWidth: Number(field("fitWidth").value), fitHeight: Number(field("fitHeight").value),
        printGridLines: input("printGridLines").checked, printHeadings: input("printHeadings").checked,
      });
      this.close();
    });
    dialog.querySelector("[data-cancel]")!.addEventListener("click", () => this.close());
    dialog.addEventListener("close", () => {
      dialog.remove();
      if (this.dialog === dialog) this.dialog = undefined;
    }, { once: true });
    dialog.showModal();
    field(focus).focus();
  }

  close(): void {
    this.dialog?.close();
    this.dialog = undefined;
  }
}
