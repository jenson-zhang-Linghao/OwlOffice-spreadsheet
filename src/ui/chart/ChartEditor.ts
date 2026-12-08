import { t } from "../../i18n/locale";
import {
  CHART_TYPES,
  chartDataForKind,
  isChartKind,
  parseChartRange,
  readChartGrouping,
  resolveChartData,
  type ChartSheetLookup,
  type SheetChart,
} from "../../model/SheetChart";
import type { Sheet } from "../../model/Sheet";
import { Draw } from "../../render/Draw";
import { paintChart } from "../../render/paintChart";

export class ChartEditor {
  private dialog?: HTMLDialogElement;

  constructor(private readonly findSheet?: ChartSheetLookup, private readonly overlayHost = document.body) {}

  open(sheet: Sheet, chart: SheetChart, existing: boolean, save: (chart: SheetChart) => void): void {
    this.close();
    const dialog = document.createElement("dialog");
    this.dialog = dialog;
    dialog.className = "ho-sheet-chart-dialog";
    dialog.setAttribute("aria-label", existing ? t("编辑图表") : t("插入图表"));
    dialog.innerHTML = `
      <form>
        <header><h2>${existing ? t("编辑图表") : t("插入图表")}</h2></header>
        <div class="ho-sheet-chart-config">
          <div class="ho-sheet-chart-fields">
            <label>${t("图表类型")} <select name="kind">${CHART_TYPES.map(({ id, label }) =>
              `<option value="${id}">${t(label)}</option>`).join("")}</select></label>
            <label>${t("系列排列")} <select name="grouping">
              <option value="">${t("簇状")}</option><option value="stacked">${t("堆积")}</option><option value="percentStacked">${t("百分比堆积")}</option>
            </select></label>
            <label>${t("数据区域")} <input name="ref" placeholder="A1:D9" autocomplete="off" spellcheck="false" required></label>
            <label>${t("系列按")} <select name="direction"><option value="columns">${t("列")}</option><option value="rows">${t("行")}</option></select></label>
            <label>${t("图表标题")} <input name="title" maxlength="140" autocomplete="off"></label>
            <label class="ho-sheet-chart-check"><input name="headers" type="checkbox"> ${t("数据含系列标题")}</label>
            <label class="ho-sheet-chart-check"><input name="categories" type="checkbox"> ${t("包含分类标签或 X 轴数值")}</label>
            <label class="ho-sheet-chart-check"><input name="legend" type="checkbox"> ${t("显示图例")}</label>
          </div>
          <div class="ho-sheet-chart-preview"><canvas aria-label="${t("图表预览")}" role="img"></canvas></div>
        </div>
        <p class="ho-sheet-chart-feedback" aria-live="polite"></p>
        <footer><button type="button" data-cancel>${t("取消")}</button><button type="submit">${existing ? t("保存") : t("插入")}</button></footer>
      </form>
    `;
    this.overlayHost.append(dialog);
    const form = dialog.querySelector<HTMLFormElement>("form")!;
    const ref = form.elements.namedItem("ref") as HTMLInputElement;
    const title = form.elements.namedItem("title") as HTMLInputElement;
    const kind = form.elements.namedItem("kind") as HTMLSelectElement;
    const grouping = form.elements.namedItem("grouping") as HTMLSelectElement;
    const direction = form.elements.namedItem("direction") as HTMLSelectElement;
    const headers = form.elements.namedItem("headers") as HTMLInputElement;
    const categories = form.elements.namedItem("categories") as HTMLInputElement;
    const legend = form.elements.namedItem("legend") as HTMLInputElement;
    const feedback = dialog.querySelector<HTMLElement>(".ho-sheet-chart-feedback")!;
    const submit = form.querySelector<HTMLButtonElement>("button[type=submit]")!;
    const canvas = dialog.querySelector("canvas")!;
    const draw = new Draw(canvas);
    if (chart.bindings) {
      ref.value = chart.bindings.map(({ values }) =>
        values?.ref ? `${values.sheet ? `${values.sheet}!` : ""}${values.ref}` : t("图表内数据")).join(", ");
      ref.readOnly = true;
      direction.disabled = true;
      headers.disabled = true;
      categories.disabled = true;
    } else {
      ref.value = chart.ref;
    }
    title.value = chart.title;
    kind.value = chart.kind;
    grouping.value = chart.grouping ?? "";
    direction.value = chart.direction;
    headers.checked = chart.headers;
    categories.checked = chart.categories;
    legend.checked = chart.legend;

    const config = (): SheetChart => {
      const range = parseChartRange(ref.value);
      const selectedKind = isChartKind(kind.value) ? kind.value : "column";
      return {
        ...chart, title: title.value.trim(), ref: chart.bindings ? chart.ref : range?.toString() ?? "",
        kind: selectedKind,
        grouping: readChartGrouping(selectedKind, grouping.value),
        direction: direction.value === "rows" ? "rows" : "columns",
        headers: headers.checked, categories: categories.checked, legend: legend.checked,
      };
    };
    const paint = () => {
      const value = config();
      grouping.disabled = value.kind !== "column" && value.kind !== "bar";
      grouping.closest("label")!.hidden = grouping.disabled;
      const range = parseChartRange(value.ref);
      const validRange = value.bindings || (range && range.eri < sheet.rows.len && range.eci < sheet.cols.len);
      const data = resolveChartData(sheet, validRange ? value : { ...value, ref: "" }, this.findSheet);
      const usable = chartDataForKind(value.kind, data);
      const hasValues = usable.series.some((series) => series.values.some((point) => point !== null));
      const hint = !validRange ? t("请输入当前工作表内的区域，例如 A1:D9。")
        : !hasValues ? (value.kind === "pie" || value.kind === "doughnut"
          ? t("请为饼图或圆环图选择包含正数的数据。") : t("该区域里没有可绘制的数值。"))
          : t("{0} 个系列 · {1} 个数据项", usable.series.length, usable.labels.length);
      submit.disabled = !validRange || !hasValues;
      feedback.textContent = hint;
      const width = Math.max(220, canvas.parentElement!.clientWidth - 16);
      const height = Math.max(175, Math.min(245, Math.round(width * 0.6)));
      if (draw.cssWidth !== width || draw.cssHeight !== height) draw.resize(width, height);
      paintChart(draw.ctx, value, data, width, height);
    };
    let previousKind = chart.kind;
    form.addEventListener("input", (event) => {
      if (event.target === kind && isChartKind(kind.value)) {
        const previousLabel = CHART_TYPES.find((entry) => entry.id === previousKind)?.label;
        if (!existing && previousLabel && title.value === t(previousLabel)) title.value = t(CHART_TYPES.find((entry) => entry.id === kind.value)!.label);
        previousKind = kind.value;
      }
      paint();
    });
    form.addEventListener("submit", (event) => {
      event.preventDefault();
      if (submit.disabled) return;
      const value = config();
      this.close();
      save(value);
    });
    dialog.querySelector("[data-cancel]")!.addEventListener("click", () => this.close());
    dialog.addEventListener("close", () => {
      observer.disconnect();
      dialog.remove();
      if (this.dialog === dialog) this.dialog = undefined;
    }, { once: true });
    const observer = new ResizeObserver(paint);
    dialog.showModal();
    observer.observe(canvas.parentElement!);
    paint();
  }

  close(): void {
    this.dialog?.close();
    this.dialog = undefined;
  }
}
