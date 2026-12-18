import { t } from "../../i18n/locale";
import {
  CHART_TYPES,
  MAX_XLS_SERIES_POINTS,
  chartDataForKind,
  isChartKind,
  parseChartRange,
  readChartGrouping,
  readChartFormat,
  supportsStacking,
  comboColumns,
  resolveChartData,
  type ChartSheetLookup,
  type SheetChart,
} from "../../model/SheetChart";
import { chartTrends } from "../../model/ChartTrend";
import type { Sheet } from "../../model/Sheet";
import { analysisFieldsMarkup, chartAnalysisFields } from "./ChartAnalysisFields";
import { chartLabelFields, labelFieldsMarkup } from "./ChartLabelFields";
import { Draw } from "../../render/Draw";
import { paintChart } from "../../render/paintChart";

export class ChartEditor {
  private dialog?: HTMLDialogElement;

  constructor(
    private readonly findSheet?: ChartSheetLookup,
    private readonly overlayHost = document.body,
    private readonly isXls = () => false,
  ) {}

  open(sheet: Sheet, chart: SheetChart, existing: boolean, save: (chart: SheetChart) => void): void {
    this.close();
    const xls = this.isXls();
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
            <label>${t("柱形系列")} <input name="columns" type="number" step="1" min="1"></label>
            <label class="ho-sheet-chart-check"><input name="secondary" type="checkbox"> ${t("折线使用次坐标轴")}</label>
            <label>${t("散点样式")} <select name="scatterStyle">
              <option value="">${t("仅标记")}</option><option value="lineMarker">${t("直线和标记")}</option>
              <option value="line">${t("直线")}</option><option value="smoothMarker">${t("平滑线和标记")}</option>
              <option value="smooth">${t("平滑线")}</option>
            </select></label>
            <label>${t("雷达样式")} <select name="radarStyle">
              <option value="">${t("带标记")}</option><option value="standard">${t("标准")}</option>
              <option value="filled">${t("填充")}</option>
            </select></label>
            <label>${t("数据区域")} <input name="ref" placeholder="A1:D9" autocomplete="off" spellcheck="false" required></label>
            <label>${t("系列按")} <select name="direction"><option value="columns">${t("列")}</option><option value="rows">${t("行")}</option></select></label>
            <label>${t("图表标题")} <input name="title" maxlength="140" autocomplete="off"></label>
            <label class="ho-sheet-chart-check"><input name="headers" type="checkbox"> ${t("数据含系列标题")}</label>
            <label class="ho-sheet-chart-check"><input name="categories" type="checkbox"> ${t("包含分类标签或 X 轴数值")}</label>
            <label class="ho-sheet-chart-check"><input name="legend" type="checkbox"> ${t("显示图例")}</label>
            ${labelFieldsMarkup()}
            ${analysisFieldsMarkup()}
            <details class="ho-sheet-chart-axes" data-chart-axes>
              <summary>${t("坐标轴标题")}</summary>
              <label><span data-category></span><input name="xTitle" maxlength="140"></label>
              <label><span data-value></span><input name="yTitle" maxlength="140"></label>
              <label>${t("次坐标轴")} <input name="secondaryTitle" maxlength="140"></label>
            </details>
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
    const columns = form.elements.namedItem("columns") as HTMLInputElement;
    const secondary = form.elements.namedItem("secondary") as HTMLInputElement;
    const direction = form.elements.namedItem("direction") as HTMLSelectElement;
    const headers = form.elements.namedItem("headers") as HTMLInputElement;
    const categories = form.elements.namedItem("categories") as HTMLInputElement;
    const legend = form.elements.namedItem("legend") as HTMLInputElement;
    const analysisPanel = form.querySelector<HTMLDetailsElement>("[data-analysis]")!;
    const analysisFields = chartAnalysisFields(form, chart.format);
    const labelFields = chartLabelFields(form, chart.format);
    const axes = form.querySelector<HTMLDetailsElement>("[data-chart-axes]")!;
    const xTitle = form.elements.namedItem("xTitle") as HTMLInputElement;
    const yTitle = form.elements.namedItem("yTitle") as HTMLInputElement;
    const secondaryTitle = form.elements.namedItem("secondaryTitle") as HTMLInputElement;
    const scatterStyle = form.elements.namedItem("scatterStyle") as HTMLSelectElement;
    const radarStyle = form.elements.namedItem("radarStyle") as HTMLSelectElement;
    xTitle.value = chart.format?.xAxis?.title ?? "";
    yTitle.value = chart.format?.valueAxis?.title ?? "";
    secondaryTitle.value = chart.format?.secondaryAxis?.title ?? "";
    scatterStyle.value = chart.format?.scatterStyle ?? "";
    radarStyle.value = chart.format?.radarStyle ?? "";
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
    secondary.checked = chart.secondary ?? (!existing || chart.kind !== "combo");
    columns.value = String(comboColumns(chart, resolveChartData(sheet, chart, this.findSheet).series.length));
    direction.value = chart.direction;
    headers.checked = chart.headers;
    categories.checked = chart.categories;
    legend.checked = chart.legend;

    const config = (): SheetChart => {
      const range = parseChartRange(ref.value);
      const selectedKind = isChartKind(kind.value) ? kind.value : "column";
      const selectedGrouping = readChartGrouping(selectedKind, grouping.value);
      return {
        ...chart,
        format: readChartFormat({
          ...analysisFields.format(labelFields.format(selectedKind), selectedKind, selectedGrouping),
          xAxis: { ...chart.format?.xAxis, title: xTitle.value },
          valueAxis: { ...chart.format?.valueAxis, title: yTitle.value },
          secondaryAxis: selectedKind === "combo" && secondary.checked
            ? { ...chart.format?.secondaryAxis, title: secondaryTitle.value } : undefined,
          scatterStyle: selectedKind === "scatter" ? scatterStyle.value : undefined,
          radarStyle: selectedKind === "radar" ? radarStyle.value : undefined,
        }),
        columnCount: selectedKind === "combo" ? columns.valueAsNumber || 1 : undefined,
        secondary: selectedKind === "combo" && secondary.checked || undefined,
        title: title.value.trim(), ref: chart.bindings ? chart.ref : range?.toString() ?? "",
        kind: selectedKind,
        grouping: selectedGrouping,
        direction: direction.value === "rows" ? "rows" : "columns",
        headers: headers.checked, categories: selectedKind === "bubble" || categories.checked, legend: legend.checked,
      };
    };
    const paint = () => {
      const value = config();
      const combo = value.kind === "combo";
      const bubble = value.kind === "bubble";
      categories.closest("label")!.hidden = bubble;
      for (const control of [columns, secondary]) {
        control.disabled = !combo;
        control.closest("label")!.hidden = !combo;
      }
      scatterStyle.closest("label")!.hidden = value.kind !== "scatter";
      radarStyle.closest("label")!.hidden = value.kind !== "radar";
      axes.hidden = ["pie", "doughnut", "radar"].includes(value.kind);
      secondaryTitle.closest("label")!.hidden = !value.secondary;
      const xy = bubble || value.kind === "scatter";
      axes.querySelector("[data-category]")!.textContent = xy ? t("X 轴") : t("分类轴");
      axes.querySelector("[data-value]")!.textContent = xy ? t("Y 轴") : t("数值轴");
      grouping.disabled = !supportsStacking(value.kind);
      grouping.options[0].textContent = value.kind === "line" || value.kind === "area" ? t("标准") : t("簇状");
      grouping.closest("label")!.hidden = grouping.disabled;
      const range = parseChartRange(value.ref);
      const validRange = value.bindings || (range && range.eri < sheet.rows.len && range.eci < sheet.cols.len);
      const data = resolveChartData(sheet, validRange ? value : { ...value, ref: "" }, this.findSheet);
      const usable = chartDataForKind(value.kind, data);
      labelFields.sync(value.kind, usable);
      const fits = chartTrends(value, usable);
      const analysisError = analysisFields.sync(value.kind, value.grouping, usable, fits);
      const hasValues = usable.series.some((series) => series.values.some((point) => point !== null));
      columns.max = String(Math.max(1, data.series.length - 1));
      if (combo && columns.valueAsNumber > Number(columns.max)) {
        columns.value = columns.max;
        value.columnCount = columns.valueAsNumber;
      }
      const needsSeries = combo && data.series.filter((entry) => entry.values.some((point) => point !== null)).length < 2;
      const lanes = range && (value.direction === "columns" ? range.colCount() : range.rowCount());
      const tooManySeries = xls && !!lanes && (lanes - Number(value.categories)) / (bubble ? 2 : 1) > 255;
      const tooManyPoints = xls && data.labels.length > MAX_XLS_SERIES_POINTS;
      const invalidBubble = bubble && ((!value.bindings && (!lanes || lanes < 3 || lanes % 2 !== 1))
        || !data.series.some((series) => series.values.some((point, i) => point !== null
          && (series.categoryNumbers ?? data.categoryNumbers)[i] != null && (series.sizes?.[i] ?? 0) > 0)));
      const hint = !validRange ? t("请输入当前工作表内的区域，例如 A1:D9。")
        : tooManyPoints ? t("XLS 图表的每个系列最多支持 32,767 个数据点。")
        : tooManySeries ? t("XLS 图表最多支持 255 个数据系列。")
        : analysisError ? analysisError
        : invalidBubble ? t("气泡图需要 X 值、Y 值和正数大小，后续按 Y 值和大小成对排列。")
        : needsSeries ? t("组合图至少需要两个数值系列。")
        : !hasValues ? (value.kind === "pie" || value.kind === "doughnut"
          ? t("请为饼图或圆环图选择包含正数的数据。") : t("该区域里没有可绘制的数值。"))
          : combo ? t("前 {0} 个系列显示为柱形，其余显示为折线。", value.columnCount)
          : t("{0} 个系列 · {1} 个数据项", usable.series.length, usable.labels.length);
      submit.disabled = !!analysisError || tooManyPoints || tooManySeries || !validRange || !hasValues || invalidBubble || needsSeries || (combo && !columns.value);
      feedback.textContent = hint;
      const width = Math.max(220, canvas.parentElement!.clientWidth - 16);
      const expanded = analysisPanel.open && !analysisPanel.hidden;
      const height = Math.max(175, Math.min(expanded ? 390 : 245, Math.round(width * (expanded ? 0.9 : 0.6))));
      if (draw.cssWidth !== width || draw.cssHeight !== height) draw.resize(width, height);
      paintChart(draw.ctx, value, data, width, height, fits);
    };
    analysisPanel.addEventListener("toggle", paint);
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
      // An explicitly replaced source no longer depends on the imported BIFF links.
      if (xls && chart.xlsIndex !== undefined && (value.ref !== chart.ref || value.direction !== chart.direction ||
        value.categories !== chart.categories || value.headers !== chart.headers)) delete value.xlsIndex;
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
