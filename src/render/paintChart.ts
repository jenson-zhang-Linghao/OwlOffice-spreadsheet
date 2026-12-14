import { getLocale, t, type Locale } from "../i18n/locale";
import { CHART_COLORS, chartDataForKind, comboColumns, type ChartAxisFormat, type ChartData, type ChartFormat, type ChartSeriesFormat, type SheetChart } from "../model/SheetChart";
import { formatCellValue } from "../model/NumberFormat";

const INK = "#17342c";
const MUTED = "#586c68";
const GRID = "#dce6e3";
const FOREGROUND = "#ffffff";
const tickFormats: Record<Locale, Intl.NumberFormat> = {
  "zh-CN": new Intl.NumberFormat("zh-CN", { notation: "compact", maximumFractionDigits: 2 }),
  en: new Intl.NumberFormat("en", { notation: "compact", maximumFractionDigits: 2 }),
};

type Plot = { x: number; y: number; w: number; h: number };
type Axis = { low: number; high: number; factor: number; locate: (value: number) => number };
type ChartAppearance = Pick<SheetChart, "kind" | "columnCount" | "secondary" | "grouping" | "title" | "legend" | "format">;

export function paintChart(
  ctx: CanvasRenderingContext2D,
  chart: ChartAppearance,
  input: ChartData,
  width: number,
  height: number,
): void {
  ctx.save();
  ctx.beginPath();
  ctx.rect(0, 0, width, height);
  ctx.clip();
  ctx.fillStyle = FOREGROUND;
  ctx.fillRect(0, 0, width, height);
  ctx.strokeStyle = GRID;
  ctx.strokeRect(0.5, 0.5, width - 1, height - 1);

  const data = chartDataForKind(chart.kind, input);
  const circular = chart.kind === "pie" || chart.kind === "doughnut";
  let top = 16;
  if (chart.title) {
    label(ctx, chart.title, width / 2, 24, width - 32, "center", INK, "600 15px system-ui");
    top = 38;
  }
  if (!data.series.some((series) => series.values.some((point) => point !== null))) {
    label(ctx, circular ? t("请选择包含正数的数据") : t("所选范围暂无数值"), width / 2, (top + height) / 2, width - 24, "center", MUTED);
    ctx.restore();
    return;
  }
  let content: Plot = { x: 0, y: top, w: width, h: height - top };
  if (chart.legend) {
    const entries = circular
      ? data.labels.flatMap((name, index) => data.series.every((entry) => entry.values[index] == null) ? [] : [{ name, color: colorAt(index) }])
      : data.series.map((series, index) => ({
        name: series.unnamedIndex === undefined ? series.name : t("系列 {0}", series.unnamedIndex),
        color: colorAt(index, chart.format),
      }));
    const position = chart.format?.legendPosition ?? "t";
    if (position === "l" || position === "r" || position === "tr") {
      const legendWidth = Math.min(120, Math.round(width * 0.26));
      const x = position === "l" ? 0 : width - legendWidth;
      paintSideLegend(ctx, entries, x, top, legendWidth, height - top);
      content = { ...content, x: position === "l" ? legendWidth : 0, w: width - legendWidth };
    } else {
      const bottom = position === "b";
      const heightUsed = paintLegend(ctx, entries, width, bottom ? height - 24 : top);
      content = { ...content, y: bottom ? top : top + heightUsed, h: content.h - heightUsed };
    }
  }
  if (chart.kind === "pie" || chart.kind === "doughnut") {
    paintPie(ctx, data, chart.kind, { x: content.x + 14, y: content.y, w: content.w - 28, h: content.h - 14 });
  } else if (chart.kind === "radar") {
    paintRadar(ctx, data, content, chart.format);
  } else {
    const left = chart.kind === "bar" ? Math.min(110, Math.max(56, content.w * 0.24)) : 54;
    const dual = chart.kind === "combo" && chart.secondary;
    const vertical = chart.kind === "bar" ? chart.format?.xAxis : chart.format?.valueAxis;
    const horizontal = chart.kind === "bar" ? chart.format?.valueAxis : chart.format?.xAxis;
    const start = left + (vertical?.title ? 15 : 0);
    const right = dual ? 54 + (chart.format?.secondaryAxis?.title ? 15 : 0) : 22;
    const plot = { x: content.x + start, y: content.y + 8, w: Math.max(1, content.w - start - right),
      h: Math.max(1, content.h - 38 - (horizontal?.title ? 16 : 0)) };
    if (horizontal?.title) label(ctx, horizontal.title, plot.x + plot.w / 2, plot.y + plot.h + 32, plot.w, "center", INK);
    const verticalTitle = (text: string, x: number) => {
      ctx.save();
      ctx.translate(x, plot.y + plot.h / 2);
      ctx.rotate(-Math.PI / 2);
      label(ctx, text, 0, 0, plot.h, "center", INK);
      ctx.restore();
    };
    if (vertical?.title) verticalTitle(vertical.title, content.x + 10);
    if (dual && chart.format?.secondaryAxis?.title) verticalTitle(chart.format.secondaryAxis.title, content.x + content.w - 10);
    paintCartesian(ctx, chart, data, plot);
  }
  ctx.restore();
}

function paintSideLegend(
  ctx: CanvasRenderingContext2D, entries: Array<{ name: string; color: string }>,
  x: number, y: number, width: number, height: number,
): void {
  const count = Math.min(entries.length, Math.floor((height - 8) / 17));
  entries.slice(0, count).forEach(({ name, color }, index) => {
    const top = y + 8 + index * 17;
    ctx.fillStyle = color;
    ctx.fillRect(x + 6, top, 9, 9);
    label(ctx, name, x + 20, top + 5, width - 24, "left", MUTED);
  });
}

function paintLegend(
  ctx: CanvasRenderingContext2D,
  entries: Array<{ name: string; color: string }>,
  width: number,
  top: number,
): number {
  ctx.font = "11px system-ui";
  const shown = entries.slice(0, Math.max(1, Math.floor((width - 24) / 68)));
  const slot = Math.min(132, (width - 24) / shown.length);
  const remainder = entries.length - shown.length;
  shown.forEach((entry, index) => {
    const more = remainder > 0 && index === shown.length - 1 ? ` · +${remainder}` : "";
    const x = 12 + index * slot;
    ctx.fillStyle = entry.color;
    ctx.fillRect(x, top + 7, 9, 9);
    label(ctx, entry.name + more, x + 13, top + 12, slot - 17, "left", MUTED);
  });
  return 25;
}

function paintPie(ctx: CanvasRenderingContext2D, data: ChartData, kind: "pie" | "doughnut", p: Plot): void {
  const outer = Math.max(4, Math.min(p.w, p.h) / 2 - 5);
  const inner = kind === "doughnut" ? outer * 0.52 : 0;
  const thickness = (outer - inner) / data.series.length;
  data.series.forEach(({ values }, index) => {
    const hole = inner + thickness * index;
    paintRing(ctx, values, p, hole, hole + thickness);
  });
}

function paintRing(ctx: CanvasRenderingContext2D, values: Array<number | null>, p: Plot, hole: number, radius: number): void {
  const maximum = values.reduce<number>((max, value) => Math.max(max, value ?? 0), 0);
  const total = values.reduce<number>((sum, value) => sum + (value ?? 0) / maximum, 0);
  const cx = p.x + p.w / 2;
  const cy = p.y + p.h / 2;
  let start = -Math.PI / 2;
  values.forEach((value, index) => {
    if (!value) return;
    const fraction = value / maximum / total;
    const end = start + fraction * Math.PI * 2;
    ctx.beginPath();
    ctx.arc(cx, cy, radius, start, end);
    if (hole) ctx.arc(cx, cy, hole, end, start, true);
    else ctx.lineTo(cx, cy);
    ctx.closePath();
    ctx.fillStyle = colorAt(index);
    ctx.fill();
    ctx.strokeStyle = FOREGROUND;
    ctx.lineWidth = 1.5;
    ctx.stroke();
    if (fraction >= 0.08 && radius >= 40 && radius - hole >= 16) {
      const middle = (start + end) / 2;
      const distance = (hole + radius) * 0.52;
      label(ctx, `${Math.round(fraction * 100)}%`, cx + Math.cos(middle) * distance,
        cy + Math.sin(middle) * distance, 40, "center", FOREGROUND, "600 10px system-ui");
    }
    start = end;
  });
}

function paintCartesian(ctx: CanvasRenderingContext2D, chart: ChartAppearance, data: ChartData, p: Plot): void {
  const { kind, format, grouping } = chart;
  const horizontal = kind === "bar";
  const bubble = kind === "bubble";
  const scatter = kind === "scatter" || bubble;
  const percentTrend = kind === "line" && format?.valueAxis?.numberFormat?.includes("%");
  const columns = kind === "combo" ? comboColumns(chart, data.series.length) : data.series.length;
  const dual = kind === "combo" && chart.secondary;
  const primary = dual ? data.series.slice(0, columns) : data.series;
  const limits = (entries: ChartData["series"], offset = 0) => entries.flatMap((entry, i) => {
    const percent = format?.series?.[offset + i]?.errorPercent;
    if (!percent || horizontal) return entry.values;
    return entry.values.flatMap((value) => {
      if (value === null) return [];
      const delta = Math.abs(value) * (percent / 100);
      return Number.isFinite(delta) ? [value - delta, value + delta] : [value];
    });
  });
  const rightScale = dual ? axis(limits(data.series.slice(columns), columns), true, format?.secondaryAxis) : undefined;
  const stacks = grouping ? stackedSeries(data, grouping === "percentStacked") : undefined;
  const valueFormat = grouping === "percentStacked" ? { numberFormat: "0%", ...format?.valueAxis } : format?.valueAxis;
  const maxSize = bubble ? data.series.reduce((max, entry) =>
    entry.sizes?.reduce<number>((peak, size) => Math.max(peak, size ?? 0), max) ?? max, 0) : 0;
  const radius = Math.min(p.w, p.h) * 0.095;
  const padding = bubble ? radius * 1.1 : 0;
  const yScale = axis(stacks?.limits ?? limits(primary), !scatter && !percentTrend, valueFormat, padding / p.h);
  const xValues = scatter ? data.series.flatMap((entry) => entry.categoryNumbers ?? data.categoryNumbers) : [];
  const numericX = xValues.some((value) => value !== null);
  const xScale = numericX ? axis(xValues, false, format?.xAxis, padding / p.w) : undefined;
  const valueX = (value: number) => p.x + yScale.locate(value) * p.w;
  const valueY = (value: number) => p.y + (1 - yScale.locate(value)) * p.h;
  const count = data.labels.length;
  const band = (horizontal ? p.h : p.w) / count;
  const category = (index: number) => (horizontal ? p.y : p.x) + band * (index + 0.5);
  const centerX = (index: number, numbers: Array<number | null>) => {
    const value = numbers[index];
    if (xScale) return value == null ? undefined : p.x + xScale.locate(value) * p.w;
    return category(index);
  };
  const baseline = Math.max(yScale.low * yScale.factor, Math.min(yScale.high * yScale.factor, 0));
  const base = horizontal ? valueX(baseline) : valueY(baseline);

  for (let index = 0; index <= 4; index += 1) {
    const ratio = index / 4;
    const value = axisTick(yScale, ratio);
    if (horizontal) {
      const x = p.x + p.w * ratio;
      line(ctx, x, p.y, x, p.y + p.h);
      label(ctx, formatTick(value, valueFormat), x, p.y + p.h + 15, 48, "center", MUTED);
    } else {
      const y = p.y + p.h * (1 - ratio);
      line(ctx, p.x, y, p.x + p.w, y);
      label(ctx, formatTick(value, valueFormat), p.x - 6, y, 46, "right", MUTED);
      if (rightScale) label(ctx, formatTick(axisTick(rightScale, ratio), format?.secondaryAxis), p.x + p.w + 6, y, 46, "left", MUTED);
    }
    if (xScale) {
      const x = p.x + p.w * ratio;
      line(ctx, x, p.y, x, p.y + p.h);
      label(ctx, formatTick(axisTick(xScale, ratio), format?.xAxis), x, p.y + p.h + 15, 48, "center", MUTED);
    }
  }
  if (!scatter) {
    if (horizontal) line(ctx, base, p.y, base, p.y + p.h, "#93aaa4");
    else line(ctx, p.x, base, p.x + p.w, base, "#93aaa4");
  }
  if (!numericX) {
    const every = Math.max(1, Math.ceil((horizontal ? 16 : 54) / band));
    data.labels.forEach((value, index) => {
      if (index % every !== 0) return;
      if (horizontal) label(ctx, value, p.x - 6, category(index), Math.min(100, p.w * 0.35), "right", MUTED);
      else label(ctx, value, category(index), p.y + p.h + 15, band * every - 4, "center", MUTED);
    });
  }

  ctx.save();
  ctx.beginPath();
  ctx.rect(p.x - 3, p.y - 3, p.w + 6, p.h + 6);
  ctx.clip();
  data.series.forEach((series, index) => {
    const color = colorAt(index, format);
    const style = format?.series?.[index];
    const analysis = !stacks && !horizontal && (style?.linearTrend || style?.errorPercent);
    if (kind === "column" || kind === "bar" || (kind === "combo" && index < columns)) {
      const centers: ChartPoint[] = [];
      const bar = band * 0.76 / (stacks ? 1 : columns);
      series.values.forEach((value, point) => {
        if (value === null) return;
        const loc = category(point) - band * 0.38 + (stacks ? 0 : bar * index);
        const stack = stacks?.series[index][point];
        const position = horizontal ? valueX : valueY;
        const start = stack ? position(stack.start) : base;
        const end = position(stack ? stack.end : value);
        if (analysis) centers.push({ x: loc + bar / 2, y: end, value });
        ctx.fillStyle = color;
        if (horizontal) ctx.fillRect(Math.min(start, end), loc, Math.abs(start - end), Math.max(0.5, bar - 1));
        else ctx.fillRect(loc, Math.min(start, end), Math.max(0.5, bar - 1), Math.abs(start - end));
        if (format?.showValues) {
          const mid = (start + end) / 2;
          label(ctx, formatTick(value, format.valueAxis), horizontal ? mid : loc + bar / 2,
            horizontal ? loc + bar / 2 : mid, horizontal ? Math.abs(end - start) : bar, "center", FOREGROUND);
        }
      });
      if (analysis) paintAnalysis(ctx, centers, style!, color, yScale, p);
      return;
    }
    const scale = rightScale && index >= columns ? rightScale : yScale;
    if (bubble) {
      if (maxSize <= 0) return;
      series.values.forEach((value, point) => {
        const x = centerX(point, series.categoryNumbers ?? data.categoryNumbers);
        const size = series.sizes?.[point];
        if (value === null || x === undefined || !size || size <= 0) return;
        const y = valueY(value);
        const r = radius * Math.sqrt(size / maxSize);
        ctx.beginPath();
        ctx.arc(x, y, r, 0, 2 * Math.PI);
        ctx.fillStyle = color;
        ctx.globalAlpha = 0.65;
        ctx.fill();
        ctx.globalAlpha = 1;
        ctx.strokeStyle = color;
        ctx.lineWidth = 1;
        ctx.stroke();
        if (format?.showValues) label(ctx, formatTick(value, valueFormat), x, y, r * 2, "center", INK);
      });
      return;
    }
    const segments: Array<Array<{ x: number; y: number; bottom: number; value: number }>> = [[]];
    series.values.forEach((value, point) => {
      const x = centerX(point, series.categoryNumbers ?? data.categoryNumbers);
      if (x === undefined || value === null) {
        if (segments[segments.length - 1].length) segments.push([]);
      } else {
        const stack = stacks?.series[index][point];
        const y = p.y + (1 - scale.locate(stack?.end ?? value)) * p.h;
        segments[segments.length - 1].push({ x, y, bottom: stack ? valueY(stack.start) : base, value });
      }
    });
    if (analysis) paintAnalysis(ctx, segments.flat(), style!, color, scale, p);
    for (const segment of segments) {
      if (!segment.length) continue;
      ctx.fillStyle = color;
      if (kind === "area" && segment.length > 1) {
        ctx.beginPath();
        ctx.moveTo(segment[0].x, segment[0].bottom);
        segment.forEach(({ x, y }) => ctx.lineTo(x, y));
        for (let i = segment.length - 1; i >= 0; i--) ctx.lineTo(segment[i].x, segment[i].bottom);
        ctx.closePath();
        ctx.globalAlpha = stacks ? 0.72 : 0.22;
        ctx.fill();
        ctx.globalAlpha = 1;
      }
      if ((!scatter || format?.scatterStyle) && segment.length > 1) {
        ctx.beginPath();
        ctx.moveTo(segment[0].x, segment[0].y);
        for (let i = 1; i < segment.length; i++) {
          const previous = segment[i - 1];
          const point = segment[i];
          if (scatter && format?.scatterStyle?.startsWith("smooth")) {
            const before = segment[i - 2] ?? previous;
            const after = segment[i + 1] ?? point;
            ctx.bezierCurveTo(previous.x + (point.x - before.x) / 6, previous.y + (point.y - before.y) / 6,
              point.x - (after.x - previous.x) / 6, point.y - (after.y - previous.y) / 6, point.x, point.y);
          } else ctx.lineTo(point.x, point.y);
        }
        ctx.strokeStyle = color;
        ctx.lineWidth = 2;
        ctx.setLineDash(seriesDash(format?.series?.[index]?.dash));
        ctx.stroke();
        ctx.setLineDash([]);
      }
      const markers = scatter ? !["line", "smooth"].includes(format?.scatterStyle ?? "") : count < 35;
      if (markers || segment.length === 1) {
        for (const { x, y } of segment) {
          ctx.beginPath();
          ctx.arc(x, y, scatter ? 3 : 2.5, 0, Math.PI * 2);
          ctx.fill();
        }
      }
      if (format?.showValues) {
        for (const { x, y, value } of segment) {
          label(ctx, formatTick(value, scale === rightScale ? format.secondaryAxis : valueFormat),
            x, Math.max(p.y + 6, y - 10), 56, "center", INK);
        }
      }
    }
  });
  ctx.restore();
}

type ChartPoint = { x: number; y: number; value: number };

function paintAnalysis(ctx: CanvasRenderingContext2D, points: ChartPoint[], style: ChartSeriesFormat, color: string, scale: Axis, p: Plot): void {
  if (style.errorPercent) {
    for (const { x, y, value } of points) {
      const half = Math.abs(value / scale.factor) * (style.errorPercent / 100) * p.h / (scale.high - scale.low);
      if (!Number.isFinite(half)) continue;
      line(ctx, x, y - half, x, y + half, MUTED);
      for (const cap of [y - half, y + half]) line(ctx, x - 3, cap, x + 3, cap, MUTED);
    }
  }
  if (!style.linearTrend || points.length < 2) return;
  // Both axes are linear so least squares also works in plot coordinates.
  let left = Infinity, right = -Infinity, meanX = 0, meanY = 0;
  for (const { x, y } of points) {
    left = Math.min(left, x);
    right = Math.max(right, x);
    meanX += x / points.length;
    meanY += y / points.length;
  }
  let covariance = 0, variance = 0;
  for (const { x, y } of points) {
    covariance += (x - meanX) * (y - meanY);
    variance += (x - meanX) ** 2;
  }
  if (!variance) return;
  const predict = (x: number) => meanY + (x - meanX) * covariance / variance;
  ctx.setLineDash([5, 3]);
  line(ctx, left, predict(left), right, predict(right), color);
  ctx.setLineDash([]);
}

function stackedSeries(data: ChartData, percent: boolean) {
  const positive = new Array<number>(data.labels.length).fill(0);
  const negative = new Array<number>(data.labels.length).fill(0);
  const maxima = percent ? data.labels.map((_, point) =>
    data.series.reduce((max, entry) => Math.max(max, Math.abs(entry.values[point] ?? 0)), 0) || 1) : [];
  const totals = percent ? maxima.map((max, point) =>
    data.series.reduce((sum, entry) => sum + Math.abs(entry.values[point] ?? 0) / max, 0) || 1) : [];
  const series = data.series.map((entry) => entry.values.map((value, point) => {
    if (value === null) return undefined;
    const group = value < 0 ? negative : positive;
    const start = group[point];
    const end = start + (percent ? value / maxima[point] / totals[point] : value);
    group[point] = end;
    return { start, end };
  }));
  return { series, limits: [...negative, ...positive] };
}

function paintRadar(ctx: CanvasRenderingContext2D, data: ChartData, p: Plot, format?: ChartFormat): void {
  const count = data.labels.length;
  const cx = p.x + p.w / 2;
  const cy = p.y + p.h / 2;
  const radius = Math.max(1, Math.min(p.w - 116, p.h - 44) / 2);
  const scale = axis(data.series.flatMap((entry) => entry.values), true, format?.valueAxis);
  const position = (index: number, level: number) => {
    const angle = index * Math.PI * 2 / count - Math.PI / 2;
    return [cx + Math.cos(angle) * level * radius, cy + Math.sin(angle) * level * radius] as const;
  };
  const trace = (levels: Array<number | null>) => {
    ctx.beginPath();
    let connected = false;
    levels.forEach((level, i) => {
      if (level === null) { connected = false; return; }
      const point = position(i, level);
      if (connected) ctx.lineTo(...point);
      else ctx.moveTo(...point);
      connected = true;
    });
    if (levels.length === count && levels.every((level) => level !== null)) ctx.closePath();
  };
  ctx.strokeStyle = GRID;
  ctx.lineWidth = 1;
  for (let i = 1; i <= 4; i += 1) {
    const level = i / 4;
    trace(Array.from({ length: count }, () => level));
    ctx.stroke();
    label(ctx, formatTick(axisTick(scale, level), format?.valueAxis), cx + 5, cy - radius * level + 7, 44, "left", MUTED);
  }
  data.labels.forEach((text, index) => {
    line(ctx, cx, cy, ...position(index, 1));
    const [x, y] = position(index, 1 + 15 / radius);
    const align = x < cx - 4 ? "right" : x > cx + 4 ? "left" : "center";
    label(ctx, text, x, y, 76, align, MUTED);
  });
  data.series.forEach(({ values }, index) => {
    const levels = values.map((value) => value === null ? null : Math.max(0, Math.min(1, scale.locate(value))));
    trace(levels);
    ctx.strokeStyle = colorAt(index, format);
    ctx.lineWidth = 2;
    ctx.setLineDash(seriesDash(format?.series?.[index]?.dash));
    ctx.stroke();
    ctx.setLineDash([]);
    ctx.fillStyle = ctx.strokeStyle;
    if (format?.radarStyle === "filled") {
      ctx.globalAlpha = 0.35;
      ctx.fill();
      ctx.globalAlpha = 1;
    }
    if (format?.radarStyle) return;
    for (const [point, level] of levels.entries()) {
      if (level === null) continue;
      ctx.beginPath();
      ctx.arc(...position(point, level), 2.3, 0, Math.PI * 2);
      ctx.fill();
    }
  });
}

function seriesDash(dash?: string): number[] {
  if (!dash) return [];
  if (/dashdotdot/i.test(dash)) return [6, 2, 1, 2, 1, 2];
  if (/dashdot/i.test(dash)) return [6, 2, 1, 2];
  if (/dot/i.test(dash)) return [1, 3];
  return /lgdash/i.test(dash) ? [9, 4] : [5, 3];
}

function formatTick(value: number, axisFormat?: ChartAxisFormat): string {
  return axisFormat?.numberFormat ? formatCellValue(value, axisFormat.numberFormat) : tickFormats[getLocale()].format(value);
}

function axis(values: Array<number | null>, includeZero: boolean, axisFormat?: ChartAxisFormat, padding = 0): Axis {
  let minimum = includeZero ? 0 : Infinity;
  let maximum = includeZero ? 0 : -Infinity;
  for (const value of values) {
    if (value === null) continue;
    minimum = Math.min(minimum, value);
    maximum = Math.max(maximum, value);
  }
  if (minimum === Infinity) {
    minimum = 0;
    maximum = 1;
  }
  minimum = axisFormat?.min ?? minimum;
  maximum = axisFormat?.max ?? maximum;
  if (minimum > maximum) [minimum, maximum] = [maximum, minimum];
  const factor = Math.max(Math.abs(minimum), Math.abs(maximum), 1);
  let low = minimum / factor;
  let high = maximum / factor;
  if (low === high) {
    low -= 0.1;
    high += 0.1;
  }
  if (padding > 0) {
    const margin = (high - low) * padding / (1 - 2 * padding);
    if (axisFormat?.min === undefined) low -= margin;
    if (axisFormat?.max === undefined) high += margin;
  }
  return { low, high, factor, locate: (value) => (value / factor - low) / (high - low) };
}

function axisTick(scale: Axis, ratio: number): number {
  return (scale.low + (scale.high - scale.low) * ratio) * scale.factor;
}

function line(ctx: CanvasRenderingContext2D, x1: number, y1: number, x2: number, y2: number, ink = GRID): void {
  ctx.beginPath();
  ctx.moveTo(x1, y1);
  ctx.lineTo(x2, y2);
  ctx.strokeStyle = ink;
  ctx.lineWidth = 1;
  ctx.stroke();
}

function label(
  ctx: CanvasRenderingContext2D,
  text: string,
  x: number,
  y: number,
  maxWidth: number,
  align: CanvasTextAlign,
  color: string,
  font = "11px system-ui",
): void {
  if (maxWidth < 6) return;
  ctx.font = font;
  let value = text.length > 160 ? text.slice(0, 160) + "…" : text;
  if (ctx.measureText(value).width > maxWidth) {
    while (value.length > 1 && ctx.measureText(`${value}…`).width > maxWidth) value = value.slice(0, -1);
    value += "…";
  }
  ctx.fillStyle = color;
  ctx.textAlign = align;
  ctx.textBaseline = "middle";
  ctx.fillText(value, x, y, maxWidth);
}

function colorAt(index: number, format?: ChartFormat): string {
  return format?.series?.[index]?.color ?? CHART_COLORS[index % CHART_COLORS.length];
}
