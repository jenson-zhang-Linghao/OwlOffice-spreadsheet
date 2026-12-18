import { t } from "../../i18n/locale";
import {
  chartLabels, LABEL_KEYS, type ChartData, type ChartFormat, type ChartKind, type ChartLabels,
} from "../../model/SheetChart";

const captions = {
  showValues: "值", showCategory: "分类名称", showSeriesName: "系列名称", showPercent: "百分比", showBubbleSize: "气泡大小",
} as const;

export function labelFieldsMarkup() {
  return `<details class="ho-sheet-chart-axes ho-sheet-chart-labels">
    <summary>${t("数据标签")}</summary>
    <label>${t("系列")} <select name="labelSeries"></select></label>
    ${Object.entries(captions).map(([name, caption]) =>
      `<label class="ho-sheet-chart-check"><input name="${name}" type="checkbox"> ${t(caption)}</label>`).join("")}
  </details>`;
}

export function chartLabelFields(form: HTMLFormElement, initial?: ChartFormat) {
  const select = form.elements.namedItem("labelSeries") as HTMLSelectElement;
  const defaults = chartLabels(initial);
  const overrides = new Map<number, ChartLabels>();
  initial?.series?.forEach((series, i) => {
    if (series.labels) overrides.set(i, chartLabels(series.labels));
  });
  const inputs = LABEL_KEYS.map(key => {
    const input = form.elements.namedItem(key) as HTMLInputElement;
    input.addEventListener("input", () => {
      if (select.value === "") {
        defaults[key] = input.checked;
        for (const entry of overrides.values()) entry[key] = input.checked;
      } else {
        const index = Number(select.value);
        overrides.set(index, { ...(overrides.get(index) ?? defaults), [key]: input.checked });
      }
    });
    return { key, input };
  });
  return {
    format(kind: ChartKind): ChartFormat {
      const format = { ...initial };
      for (const key of LABEL_KEYS) delete format[key];
      Object.assign(format, chartLabels(defaults, kind));
      if (overrides.size) {
        format.series = [...(initial?.series ?? [])];
        for (const [index, labels] of overrides) {
          format.series[index] = { ...format.series[index], labels: chartLabels(labels, kind) };
        }
      }
      return format;
    },
    sync(kind: ChartKind, data: ChartData) {
      const names = data.series.map((entry, index) => entry.unnamedIndex === undefined
        ? entry.name : t("系列 {0}", index + 1));
      if (select.options.length !== names.length + 1 || names.some((name, i) => select.options[i + 1].text !== name)) {
        const selected = select.value;
        select.replaceChildren(new Option(t("全部系列"), ""));
        names.forEach((name, index) => select.add(new Option(name, String(index))));
        if (names.length > 1 && Number(selected) < names.length) select.value = selected;
      }
      select.closest("label")!.hidden = names.length <= 1;
      const items = select.value === "" ? names.map((_, i) => overrides.get(i) ?? defaults)
        : [overrides.get(Number(select.value)) ?? defaults];
      for (const { key, input } of inputs) {
        input.closest("label")!.hidden = (key === "showPercent" && kind !== "pie" && kind !== "doughnut")
          || (key === "showBubbleSize" && kind !== "bubble");
        input.checked = !!(items[0] ?? defaults)[key];
        input.indeterminate = items.some(item => !!item[key] !== input.checked);
      }
    },
  };
}
