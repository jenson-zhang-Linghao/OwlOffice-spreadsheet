import { t } from "../../i18n/locale";
import type { TrendCurve } from "../../model/ChartTrend";
import {
  supportsChartAnalysis, trendOrder, type ChartData, type ChartFormat, type ChartGrouping, type ChartKind,
} from "../../model/SheetChart";

export function analysisFieldsMarkup() {
  return `<details class="ho-sheet-chart-axes" data-analysis>
    <summary>${t("趋势线和误差线")}</summary>
    <label>${t("系列")} <select name="analysisSeries"></select></label>
    <label>${t("趋势线")} <select name="trendType">
      <option value="none">${t("无")}</option><option value="linear">${t("线性")}</option>
      <option value="poly">${t("多项式")}</option>
    </select></label>
    <label>${t("阶数")} <select name="polynomialOrder">
      ${[2, 3, 4, 5, 6].map(order => `<option>${order}</option>`).join("")}
    </select></label>
    <label class="ho-sheet-chart-check"><input type="checkbox" name="showEquation"> ${t("显示趋势线公式")}</label>
    <label class="ho-sheet-chart-check"><input type="checkbox" name="showRSquared"> ${t("显示 R² 值")}</label>
    <label class="ho-sheet-chart-check"><input type="checkbox" name="enableErrors"> ${t("双向百分比误差线")}</label>
    <label>${t("误差 (%)")} <input type="number" name="errorPercent" min="0" step="any"></label>
  </details>`;
}

interface Settings {
  order: number;
  polynomialOrder: number;
  showEquation: boolean;
  showRSquared: boolean;
  enableErrors: boolean;
  percent: string;
}

export function chartAnalysisFields(form: HTMLFormElement, initial?: ChartFormat) {
  const panel = form.querySelector<HTMLDetailsElement>("[data-analysis]")!;
  const select = form.elements.namedItem("analysisSeries") as HTMLSelectElement;
  const input = (name: string) => form.elements.namedItem(name) as HTMLInputElement;
  const trend = form.elements.namedItem("trendType") as HTMLSelectElement;
  const degree = form.elements.namedItem("polynomialOrder") as HTMLSelectElement;
  const equation = input("showEquation"), rSquared = input("showRSquared");
  const errors = input("enableErrors"), percent = input("errorPercent");
  const settings = new Map<number, Settings>();
  let displayed = -1;
  function get(index: number): Settings {
    const entry = initial?.series?.[index];
    return settings.get(index) ?? {
      order: trendOrder(entry), polynomialOrder: entry?.polynomialOrder ?? 2,
      showEquation: !!entry?.showEquation, showRSquared: !!entry?.showRSquared,
      enableErrors: !!entry?.errorPercent, percent: String(entry?.errorPercent ?? 5),
    };
  }
  panel.addEventListener("input", event => {
    if (event.target === select) return;
    settings.set(select.selectedIndex, {
      order: trend.value === "poly" ? Number(degree.value) : trend.value === "linear" ? 1 : 0,
      polynomialOrder: Number(degree.value),
      showEquation: equation.checked, showRSquared: rSquared.checked,
      enableErrors: errors.checked, percent: percent.value,
    });
  });

  return {
    format(base: ChartFormat, kind: ChartKind, grouping?: ChartGrouping): ChartFormat {
      const supported = supportsChartAnalysis(kind, grouping);
      const series = [...(base.series ?? [])];
      const count = Math.max(series.length, ...Array.from(settings.keys(), index => index + 1));
      for (let i = 0; i < count; i++) {
        if (!series[i] && !settings.has(i)) continue;
        const state = get(i);
        const order = supported ? state.order : 0;
        series[i] = {
          ...series[i], linearTrend: order === 1, polynomialOrder: order > 1 ? order : undefined,
          showEquation: order > 0 && state.showEquation, showRSquared: order > 0 && state.showRSquared,
          errorPercent: supported && state.enableErrors ? Number(state.percent) : undefined,
        };
      }
      return { ...base, series };
    },
    sync(kind: ChartKind, grouping: ChartGrouping | undefined, data: ChartData, fits: Array<TrendCurve | undefined>) {
      panel.hidden = !supportsChartAnalysis(kind, grouping) || !data.series.length;
      if (panel.hidden) {
        percent.disabled = true;
        return "";
      }
      const names = data.series.map((series, index) =>
        series.unnamedIndex === undefined ? series.name : t("系列 {0}", index + 1));
      if (names.length !== select.options.length || names.some((name, i) => name !== select.options[i].text)) {
        const previous = select.selectedIndex;
        select.replaceChildren();
        names.forEach((name, i) => select.add(new Option(name, String(i))));
        select.selectedIndex = previous >= 0 && previous < names.length ? previous : 0;
      }
      select.closest("label")!.hidden = names.length === 1;
      const index = select.selectedIndex;
      if (index !== displayed) {
        const state = get(index);
        trend.value = state.order > 1 ? "poly" : state.order === 1 ? "linear" : "none";
        degree.value = String(state.polynomialOrder);
        equation.checked = state.showEquation;
        rSquared.checked = state.showRSquared;
        errors.checked = state.enableErrors;
        percent.value = state.percent;
        displayed = index;
      }
      degree.disabled = trend.value !== "poly";
      degree.closest("label")!.hidden = degree.disabled;
      for (const field of [equation, rSquared]) {
        field.disabled = trend.value === "none";
        field.closest("label")!.hidden = field.disabled;
      }
      percent.disabled = !errors.checked;
      percent.closest("label")!.hidden = !errors.checked;
      for (let i = 0; i < names.length; i++) {
        const state = get(i);
        if (state.order && !fits[i]) {
          return t("系列“{0}”无法拟合，请检查数据，至少需要 {1} 个不同的有效横坐标。", names[i], state.order + 1);
        }
        if (state.enableErrors && !(Number(state.percent) > 0 && Number.isFinite(Number(state.percent)))) {
          return t("请为系列“{0}”输入大于零的误差百分比。", names[i]);
        }
      }
      return "";
    },
  };
}
