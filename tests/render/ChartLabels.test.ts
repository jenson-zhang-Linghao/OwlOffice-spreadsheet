import { describe, expect, it } from "vitest";
import { paintChart } from "../../src/render/paintChart";
import type { ChartData, ChartFormat, ChartKind } from "../../src/model/SheetChart";

function render(kind: ChartKind, data: ChartData, format?: ChartFormat) {
  const labels: string[] = [];
  const drawing = {
    font: "",
    measureText: (text: string) => ({ width: text.length * 6 }),
    fillText(text: string) {
      if (this.font === "500 11px system-ui") labels.push(text);
    },
  };
  const ctx = new Proxy(drawing, {
    get: (target, key) => Reflect.get(target, key) ?? (() => {}),
  }) as unknown as CanvasRenderingContext2D;
  paintChart(ctx, { title: "", legend: false, kind, format }, data, 500, 320);
  return labels;
}

describe("canvas chart data labels", () => {
  it("computes percentages per ring and updates them when the source changes", () => {
    const data: ChartData = {
      labels: ["East", "West"], categoryNumbers: [null, null],
      series: [{ name: "A", values: [2, 6] }, { name: "B", values: [1, 1] }],
    };
    expect(render("pie", data)).toEqual([]);
    const format = { showValues: true, showCategory: true, showPercent: true };
    expect(render("doughnut", data, format)).toEqual([
      "East, 2, 25%", "West, 6, 75%", "East, 1, 50%", "West, 1, 50%",
    ]);
    data.series[0].values[0] = 6;
    expect(render("pie", data, format)).toEqual(["East, 6, 50%", "West, 6, 50%"]);
  });

  it("uses actual point indices across gaps and formats series independently", () => {
    const data: ChartData = {
      labels: ["A", "B", "C"], categoryNumbers: [1, 2, 3],
      series: [{ name: "Ratio", values: [null, 0.25, 0.55], sizes: [null, 6, 12] }],
    };
    const format = { showCategory: true, showValues: true, showBubbleSize: true, valueAxis: { numberFormat: "0%" } };
    expect(render("bubble", data, format)).toEqual(["B, 25%, 6", "C, 55%, 12"]);
    expect(render("line", data, format)).toEqual(["B, 25%", "C, 55%"]);
    expect(render("radar", data, { ...format, radarStyle: "filled" })).toEqual(["B, 25%", "C, 55%"]);
    data.series.unshift({ name: "Sales", values: [1, 2, 3] });
    expect(render("column", data, { showValues: true, series: [{ labels: {} }, { labels: { showSeriesName: true } }] }))
      .toEqual(["Ratio", "Ratio"]);
  });

  it("limits overlapping values in dense charts", () => {
    const values = Array.from({ length: 1000 }, (_, i) => i);
    const data = { labels: values.map(String), categoryNumbers: values, series: [{ name: "Dense", values }] };
    const labels = render("scatter", data, { showValues: true });
    expect(labels.length).toBeGreaterThan(1);
    expect(labels.length).toBeLessThan(values.length);
  });
});
