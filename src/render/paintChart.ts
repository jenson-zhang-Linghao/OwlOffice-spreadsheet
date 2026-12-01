import { CHART_COLORS, chartDataForKind, type ChartData, type ChartKind, type SheetChart } from "../model/SheetChart";

const INK = "#17342c";
const MUTED = "#586c68";
const GRID = "#dce6e3";
const FOREGROUND = "#ffffff";
const tickFormat = new Intl.NumberFormat("zh-CN", { notation: "compact", maximumFractionDigits: 2 });

type Plot = { x: number; y: number; w: number; h: number };
type Axis = { low: number; high: number; factor: number; locate: (value: number) => number };

export function paintChart(
  ctx: CanvasRenderingContext2D,
  chart: Pick<SheetChart, "kind" | "title" | "legend">,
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
  if (!data.series.length) {
    label(ctx, circular ? "请选择包含正数的数据" : "所选范围暂无数值", width / 2, (top + height) / 2, width - 24, "center", MUTED);
    ctx.restore();
    return;
  }
  if (chart.legend) {
    const entries = circular
      ? data.labels.flatMap((name, index) => data.series[0].values[index] === null ? [] : [{ name, color: colorAt(index) }])
      : data.series.map((series, index) => ({ name: series.name, color: colorAt(index) }));
    top += paintLegend(ctx, entries, width, top);
  }
  if (chart.kind === "pie" || chart.kind === "doughnut") {
    paintPie(ctx, data, chart.kind, { x: 14, y: top, w: width - 28, h: height - top - 14 });
  } else {
    const left = chart.kind === "bar" ? Math.min(110, Math.max(56, width * 0.24)) : 54;
    const plot = { x: left, y: top + 8, w: width - left - 22, h: height - top - 38 };
    paintCartesian(ctx, chart.kind, data, plot);
  }
  ctx.restore();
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
  const values = data.series[0].values;
  const maximum = values.reduce<number>((max, value) => Math.max(max, value ?? 0), 0);
  const total = values.reduce<number>((sum, value) => sum + (value ?? 0) / maximum, 0);
  const cx = p.x + p.w / 2;
  const cy = p.y + p.h / 2;
  const radius = Math.max(4, Math.min(p.w, p.h) / 2 - 5);
  const hole = kind === "doughnut" ? radius * 0.52 : 0;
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
    if (fraction >= 0.08 && radius >= 40) {
      const middle = (start + end) / 2;
      const distance = (hole + radius) * 0.52;
      label(ctx, `${Math.round(fraction * 100)}%`, cx + Math.cos(middle) * distance,
        cy + Math.sin(middle) * distance, 40, "center", FOREGROUND, "600 10px system-ui");
    }
    start = end;
  });
}

function paintCartesian(ctx: CanvasRenderingContext2D, kind: ChartKind, data: ChartData, p: Plot): void {
  const horizontal = kind === "bar";
  const scatter = kind === "scatter";
  const yScale = axis(data.series.flatMap((entry) => entry.values), !scatter);
  const numericX = scatter && data.categoryNumbers.some((value) => value !== null);
  const xScale = numericX ? axis(data.categoryNumbers, false) : undefined;
  const valueX = (value: number) => p.x + yScale.locate(value) * p.w;
  const valueY = (value: number) => p.y + (1 - yScale.locate(value)) * p.h;
  const count = data.labels.length;
  const band = (horizontal ? p.h : p.w) / count;
  const category = (index: number) => (horizontal ? p.y : p.x) + band * (index + 0.5);
  const centerX = (index: number) => {
    const value = data.categoryNumbers[index];
    if (xScale) return value === null ? undefined : p.x + xScale.locate(value) * p.w;
    return category(index);
  };
  const base = horizontal ? valueX(0) : valueY(0);

  for (let index = 0; index <= 4; index += 1) {
    const ratio = index / 4;
    const value = axisTick(yScale, ratio);
    if (horizontal) {
      const x = p.x + p.w * ratio;
      line(ctx, x, p.y, x, p.y + p.h);
      label(ctx, tickFormat.format(value), x, p.y + p.h + 15, 48, "center", MUTED);
    } else {
      const y = p.y + p.h * (1 - ratio);
      line(ctx, p.x, y, p.x + p.w, y);
      label(ctx, tickFormat.format(value), p.x - 6, y, p.x - 10, "right", MUTED);
    }
    if (xScale) {
      const x = p.x + p.w * ratio;
      line(ctx, x, p.y, x, p.y + p.h);
      label(ctx, tickFormat.format(axisTick(xScale, ratio)), x, p.y + p.h + 15, 48, "center", MUTED);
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
      if (horizontal) label(ctx, value, p.x - 6, category(index), p.x - 10, "right", MUTED);
      else label(ctx, value, category(index), p.y + p.h + 15, band * every - 4, "center", MUTED);
    });
  }

  ctx.save();
  ctx.beginPath();
  ctx.rect(p.x - 3, p.y - 3, p.w + 6, p.h + 6);
  ctx.clip();
  data.series.forEach((series, index) => {
    const color = colorAt(index);
    if (kind === "column" || kind === "bar") {
      const bar = band * 0.76 / data.series.length;
      series.values.forEach((value, point) => {
        if (value === null) return;
        const loc = category(point) - band * 0.38 + bar * index;
        ctx.fillStyle = color;
        if (horizontal) ctx.fillRect(Math.min(base, valueX(value)), loc, Math.abs(base - valueX(value)), Math.max(0.5, bar - 1));
        else ctx.fillRect(loc, Math.min(base, valueY(value)), Math.max(0.5, bar - 1), Math.abs(base - valueY(value)));
      });
      return;
    }
    const segments: Array<Array<{ x: number; y: number }>> = [[]];
    series.values.forEach((value, point) => {
      const x = centerX(point);
      if (x === undefined || value === null) {
        if (segments[segments.length - 1].length) segments.push([]);
      } else {
        segments[segments.length - 1].push({ x, y: valueY(value) });
      }
    });
    for (const segment of segments) {
      if (!segment.length) continue;
      ctx.fillStyle = color;
      if (kind === "area" && segment.length > 1) {
        ctx.beginPath();
        ctx.moveTo(segment[0].x, base);
        segment.forEach(({ x, y }) => ctx.lineTo(x, y));
        ctx.lineTo(segment[segment.length - 1].x, base);
        ctx.closePath();
        ctx.globalAlpha = 0.22;
        ctx.fill();
        ctx.globalAlpha = 1;
      }
      if (!scatter && segment.length > 1) {
        ctx.beginPath();
        ctx.moveTo(segment[0].x, segment[0].y);
        segment.slice(1).forEach(({ x, y }) => ctx.lineTo(x, y));
        ctx.strokeStyle = color;
        ctx.lineWidth = 2;
        ctx.stroke();
      }
      if (scatter || count < 35 || segment.length === 1) {
        for (const { x, y } of segment) {
          ctx.beginPath();
          ctx.arc(x, y, scatter ? 3 : 2.5, 0, Math.PI * 2);
          ctx.fill();
        }
      }
    }
  });
  ctx.restore();
}

function axis(values: Array<number | null>, includeZero: boolean): Axis {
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
  const factor = Math.max(Math.abs(minimum), Math.abs(maximum), 1);
  let low = minimum / factor;
  let high = maximum / factor;
  if (low === high) {
    low -= 0.1;
    high += 0.1;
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

function colorAt(index: number): string {
  return CHART_COLORS[index % CHART_COLORS.length];
}
