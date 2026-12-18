import type { LegacyChart, Sheet } from "../../model/Sheet";
import {
  applyChartLabels, MAX_XLS_SERIES_POINTS, parseChartRange, readSheetCharts, supportsChartAnalysis, type ChartFormat, type ChartGrouping, type ChartKind,
  type ChartSeriesBinding, type ChartSeriesFormat,
} from "../../model/SheetChart";
import { BiffStream, biffString, MAX_XLS_COLS } from "./biff";
import { excelColorToCss } from "../xlsx/excelColor";
import { FORMATS } from "./biffStyles";
import { binaryView } from "./CompoundFile";
import { BiffChartAnalysis } from "./chartAnalysis";
import { BiffChartLabels } from "./chartLabels";
import { chartSource } from "./chartSource";
import { RETAINED_CHART } from "./readDrawings";

function chartBounds(sheet: Sheet, anchor: Uint8Array) {
  const view = binaryView(anchor);
  const word = (at: number) => view.getUint16(at, true);
  if (Math.max(word(2), word(10)) >= MAX_XLS_COLS) return;
  sheet.cols.len = Math.max(sheet.cols.len, word(2) + 1, word(10) + 1);
  sheet.rows.len = Math.max(sheet.rows.len, word(6) + 1, word(14) + 1);
  const xAt = (at: number) => sheet.colLeft(word(at)) + sheet.cols.visibleWidth(word(at)) * word(at + 2) / 1024;
  const yAt = (at: number) => sheet.rowTop(word(at)) + sheet.visibleRowHeight(word(at)) * word(at + 2) / 256;
  const x = xAt(2), y = yAt(6), width = xAt(10) - x, height = yAt(14) - y;
  if (width > 0 && height > 0) return { x, y, width, height };
}

interface Plot {
  kind: ChartKind;
  secondary: boolean;
  grouping?: ChartGrouping;
}

interface SeriesStyle {
  group?: number;
  line?: boolean;
  marker?: boolean;
  smooth?: boolean;
}

// SerToCrt selects a ChartFormat by its drawing order, not by stream position.
// Keep unfamiliar group combinations opaque instead of silently changing axes.
function resolvePlot(groups: Map<number, Plot>, styles: SeriesStyle[], format: ChartFormat) {
  const series = styles.map(style => groups.get(style.group ?? -1));
  const first = series[0];
  if (!first || first.secondary || series.some(plot => !plot)) return;
  if (groups.size === 2) {
    const columnCount = series.findIndex(plot => plot !== first);
    const line = series[columnCount];
    if (first.kind !== "column" || first.grouping || !line || line.kind !== "line" || line.grouping ||
      series.slice(columnCount).some(plot => plot !== line)) return;
    return { kind: "combo" as const, columnCount, secondary: line.secondary };
  }
  if (groups.size !== 1) return;
  if (first.kind === "scatter") {
    const style = ({ line, marker, smooth }: SeriesStyle) => {
      if (line === false) return undefined;
      if (smooth) return marker === false ? "smooth" : "smoothMarker";
      return marker === false ? "line" : "lineMarker";
    };
    format.scatterStyle = style(styles[0]);
    if (styles.some(item => style(item) !== format.scatterStyle)) return;
  } else if (first.kind === "radar" && format.radarStyle !== "filled") {
    if (styles.every(item => item.marker === false)) format.radarStyle = "standard";
    else if (styles.some(item => item.marker === false)) return;
  }
  return first;
}

function preview(sheet: Sheet, legacy: LegacyChart, xlsIndex: number, sheets: Map<number, Sheet>) {
  const links = new Map(legacy.references.map(ref => [ref.offset, ref]));
  const bindings: ChartSeriesBinding[] = [];
  const labels = new BiffChartLabels();
  const analysis = new BiffChartAnalysis();
  const primarySlots = new Map<number, ChartSeriesFormat>();
  let slot = 0, parent: ChartSeriesFormat | undefined;
  const colors: ChartSeriesFormat[] = [];
  const format: ChartFormat = { series: colors };
  let series: ChartSeriesBinding | undefined;
  const groups = new Map<number, Plot>();
  const styles: SeriesStyle[] = [];
  let group = -1, secondary = false, sizes = 0;
  let title = "", text = "", legend = false, axis = -1, points = 0, categories = 0;
  for (const record of new BiffStream(legacy.data).records(0)) {
    labels.read(record);
    const { id, bytes, view, offset } = record;
    const word = (at: number) => view.getUint16(at, true);
    const style = styles[styles.length - 1];
    if (id === 0x103a || id === 0x103f || id === 0x1061) return; // 3D, surface, pie-of-pie
    if (parent) {
      if (!analysis.read(parent, record)) return;
      parent = undefined;
      continue;
    }
    if (id === 0x1003) {
      // A primary series can have one trend and two error directions.
      if (++slot > 255 * 4 || series) return;
      series = {};
      bindings.push(series);
      colors.push({});
      styles.push({});
    } else if (id === 0x1045 && series) {
      if (bindings.length > 255) return;
      style.group = word(0);
      primarySlots.set(slot, colors[colors.length - 1]);
      series = undefined;
    } else if (id === 0x104a && series) {
      // An auxiliary Series can occur between two real series. Retain the
      // original slots for both SerParent and linked data labels.
      parent = primarySlots.get(word(0));
      if (!parent || series.values || series.categories || series.sizes) return;
      colors.pop();
      bindings.pop();
      styles.pop();
      series = undefined;
    } else if (id === 0x104b || id === 0x105b || id === 0x104a) {
      return;
    } else if (id === 0x1051 && word(6)) {
      const role = (["title", "values", "categories", "sizes"] as const)[bytes[0]];
      const link = links.get(offset + 13);
      const target = link && sheets.get(link.index);
      const range = link && parseChartRange(link.ref);
      if (!series || !role || !link || !target || !range || (range.rowCount() > 1 && range.colCount() > 1)) return;
      const count = range.rowCount() * range.colCount();
      if (role === "title" && count !== 1) return;
      if (role === "values") points += count;
      if (role === "categories") categories += count;
      if (role === "sizes") sizes += count;
      if (count > MAX_XLS_SERIES_POINTS || points > 50000 || categories > 50000 || sizes > 50000) return;
      series[role] = { ref: link.ref, ...(target !== sheet && { sheet: target.name }) };
    } else if (series && (id === 0x1007 || id === 0x1009 || id === 0x100a)) {
      if (id === 0x1007) style.line = word(4) !== 5;
      if (id === 0x1009) style.marker = word(8) !== 0 || !!(word(10) & 1);
      if (id === 0x1007 ? !style.line : !word(8)) continue;
      const color = colors[colors.length - 1];
      if (id === 0x1009) {
        // For unconnected points the marker is the only visible part of the series.
        // Some producers leave an all-white RGB placeholder beside the palette index.
        if (!style.line && !(word(10) & 1)) {
          const indexed = word(12);
          if (indexed < 64) color.color = indexed < 8 ? excelColorToCss({ indexed }) : legacy.palette[indexed - 8];
        }
      } else {
        color.color = "#" + Array.from(bytes.subarray(0, 3), n => n.toString(16).padStart(2, "0")).join("");
      }
    } else if (series && id === 0x105d) {
      style.smooth = !!(word(0) & 1);
    } else if (id === 0x1041) {
      if (word(0) > 1) return;
      secondary = word(0) === 1;
      axis = -1;
    } else if (id === 0x1014) {
      group = word(18);
      if (groups.has(group)) return;
    } else if ((id >= 0x1017 && id <= 0x101b) || id === 0x103e || id === 0x1040) {
      if (group < 0 || groups.has(group)) return;
      let kind: ChartKind, grouping: ChartGrouping | undefined;
      if (id === 0x101b) {
        kind = word(4) & 1 ? "bubble" : "scatter";
      } else if (id === 0x103e || id === 0x1040) {
        kind = "radar";
        if (id === 0x1040) format.radarStyle = "filled";
      } else if (id === 0x1019) {
        kind = word(2) ? "doughnut" : "pie";
      } else {
        const flags = id === 0x1017 ? word(4) >> 1 : word(0);
        kind = id === 0x1017 ? (word(4) & 1 ? "bar" : "column") : id === 0x1018 ? "line" : "area";
        grouping = flags & 2 ? "percentStacked" : flags & 1 ? "stacked" : undefined;
      }
      groups.set(group, { kind, grouping, secondary });
    } else if (id === 0x1015) {
      legend = true;
      format.legendPosition = (["b", "tr", "t", "r", "l"] as const)[bytes[16]];
    } else if (id === 0x101d) {
      axis = word(0);
    } else if (id === 0x104e && (axis === 1 || (axis === 0 && !secondary))) {
      const numberFormat = legacy.formats.find(f => f.offset === offset + 4)?.code ?? FORMATS[word(0)];
      const key = axis === 0 ? "xAxis" : secondary ? "secondaryAxis" : "valueAxis";
      if (numberFormat) format[key] = { ...format[key], numberFormat };
    } else if (id === 0x100d) {
      text = biffString(bytes, 3, bytes[2]).text;
      // Excel caches the current series title after a cell link. A literal
      // name would hide that link and prevent editing a contiguous range.
      if (series && !series.title) series.name = text;
    } else if (id === 0x1027) {
      if (word(0) === 1) title = text;
      const key = secondary ? "secondaryAxis" : "valueAxis";
      if (word(0) === 2) format[key] = { ...format[key], title: text };
      if (word(0) === 3 && !secondary) format.xAxis = { ...format.xAxis, title: text };
      text = "";
    }
  }
  if (parent || series || !analysis.complete()) return;
  const plot = resolvePlot(groups, styles, format);
  if (!plot || bindings.some(item => !item.values)) return;
  const { kind } = plot;
  if (slot !== bindings.length && !supportsChartAnalysis(kind, "grouping" in plot ? plot.grouping : undefined)) return;
  applyChartLabels(format, Array.from(primarySlots.keys(), id => labels.get(id - 1, kind)));
  if (bindings.some(item => !!item.sizes !== (kind === "bubble"))) return;
  if (kind === "pie" && bindings.length !== 1) return;
  const bounds = chartBounds(sheet, legacy.anchor);
  if (!bounds) return;
  return readSheetCharts([{
    id: xlsIndex, xlsIndex, ...plot, title, legend, bounds, format, ...chartSource(bindings, kind),
  }])[0];
}

// Cross-sheet links can point forward. Resolve them after reading every sheet.
export function attachXlsCharts(sheets: Sheet[], warnings: Set<string>) {
  const byIndex = new Map(sheets.map(sheet => [sheet.xlsSourceIndex!, sheet]));
  for (const sheet of sheets) {
    sheet.xlsCharts.forEach((legacy, index) => {
      try {
        legacy.preview = preview(sheet, legacy, index, byIndex);
      } catch (error) {
        if (!(error instanceof RangeError)) throw error;
      }
      if (legacy.preview) sheet.charts.push(structuredClone(legacy.preview));
      else warnings.add(RETAINED_CHART);
    });
  }
}
