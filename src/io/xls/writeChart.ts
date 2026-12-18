import { PT_TO_PX } from "../../shared/constants";
import { CellRange } from "../../model/CellRange";
import type { Sheet } from "../../model/Sheet";
import { CHART_COLORS, MAX_XLS_SERIES_POINTS, comboColumns, resolveChartData, seriesLabels, supportsChartAnalysis, type ChartReference, type SheetChart } from "../../model/SheetChart";
import type { Workbook } from "../../model/Workbook";
import { BiffWriter, checkPosition } from "./BiffWriter";
import { writeChartAnalysis } from "./chartAnalysis";
import { attachedFlags, writeChartLabels } from "./chartLabels";
import { chartLinks } from "./chartSource";
import type { WriteStyles } from "./writeStyles";

// Chart dimensions use 16.16 fixed-point units, measured in points.
export const CHART_UNITS_PER_PX = 65536 / PT_TO_PX;

export function chartAnchor(sheet: Sheet, chart: SheetChart, flags = 0) {
  const out = new BiffWriter().word(flags);
  const point = (x: number, y: number) => {
    const col = sheet.findColAt(x), row = sheet.findRowAt(y);
    const dx = col ? (x - col.left) / col.width : (x - sheet.contentWidth()) / sheet.cols.width;
    const dy = row ? (y - row.top) / row.height : (y - sheet.contentHeight()) / sheet.rows.height;
    const ci = col?.ci ?? sheet.cols.len + Math.floor(dx);
    const ri = row?.ri ?? sheet.rows.len + Math.floor(dy);
    checkPosition(ri, ci);
    out.word(ci).word(Math.min(1023, Math.round(dx % 1 * 1024)))
      .word(ri).word(Math.min(255, Math.round(dy % 1 * 256)));
  };
  const { x, y, width, height } = chart.bounds;
  point(x, y);
  point(x + width, y + height);
  return out.data();
}

function formula(book: Workbook, sheet: Sheet, link?: ChartReference) {
  const tokens = new BiffWriter();
  if (link) {
    const index = link.sheet ? book.sheets.findIndex(s => s.name.toLowerCase() === link.sheet!.toLowerCase())
      : book.sheets.indexOf(sheet);
    if (index < 0 || !link.ref) return;
    const range = CellRange.valueOf(link.ref);
    checkPosition(range.eri, range.eci);
    if (range.multiple()) tokens.byte(0x3b).word(index).range(range);
    else tokens.byte(0x3a).word(index).word(range.sri).word(range.sci);
  }
  return tokens.data();
}

// BIFF8 chart substream. BEGIN/END groups delimit series, axes, plot and text.
export function writeChart(book: Workbook, sheet: Sheet, chart: SheetChart, styles: WriteStyles) {
  const { kind, grouping, format, bounds } = chart;
  let links = chartLinks(chart);
  if (kind === "pie" && links.length > 1) {
    // Match the preview, which displays the first series containing positive values.
    const data = resolveChartData(sheet, { ...chart, bindings: links }, name => book.sheets.find(s => s.name === name));
    const index = data.series.findIndex(series => series.values.some(value => value !== null && value > 0));
    links = [links[Math.max(0, index)]];
  }
  if (!links.length || links.length > 255) return;
  const labels = links.map((_, index) => seriesLabels(format, index, kind));
  const combo = kind === "combo";
  if (combo && links.length < 2) return;
  const split = combo ? comboColumns(chart, links.length) : links.length;
  const dual = combo && !!chart.secondary;
  const xy = kind === "scatter" || kind === "bubble";
  const circular = kind === "pie" || kind === "doughnut";
  const out = new BiffWriter();
  const group = (write: () => void) => {
    out.record(0x1033);
    write();
    out.record(0x1034);
  };
  const text = (role: number, title?: string) => {
    if (role && !title) return;
    out.record(0x1025, w => w.word(0x202).word(1).bytes(new Uint8Array(20))
      .word(role ? 0x80 : 0xb0).word(8).dword(0));
    group(() => {
      if (role) out.record(0x104f, w => w.word(2).word(2).bytes(new Uint8Array(16)));
      out.record(0x1026, w => w.word(styles.font(role === 1 ? { font: { size: 14, bold: true } } : {})));
      if (!role) return;
      out.record(0x1051, w => w.byte(0).byte(1).dword(0).word(0));
      out.record(0x100d, w => w.word(0).string(title!, true));
      out.record(0x1027, w => w.word(role).dword(0));
    });
  };
  const axis = (type: number, secondary: boolean) => {
    out.record(0x101d, w => w.word(type).bytes(new Uint8Array(16)));
    group(() => {
      if (type === 0 && !xy) {
        out.record(0x1020, w => w.word(1).word(1).word(1).word(secondary ? 3 : 1));
        out.record(0x1062, w => w.bytes(new Uint8Array(16)).word(0x6f));
      } else {
        out.record(0x101f, w => w.bytes(new Uint8Array(40)).word(0x11f));
        const code = (type === 0 ? format?.xAxis : secondary ? format?.secondaryAxis : format?.valueAxis)?.numberFormat;
        if (code) out.record(0x104e, w => w.word(styles.format(code)));
      }
      // A secondary category axis is needed for the line group but has no labels.
      out.record(0x101e, w => w.dword(secondary && !type ? 0x01000000 : 0x01030000)
        .bytes(new Uint8Array(22)).word(8).word(0));
      out.record(0x1026, w => w.word(styles.font({})));
    });
  };
  out.bof(0x20);
  out.record(0x14);
  out.record(0x15);
  out.record(0x83, w => w.word(0));
  out.record(0x84, w => w.word(0));
  out.record(0xa1, w => w.word(0).word(100).word(0).word(1).word(1).word(6)
    .word(300).word(300).double(0.5).double(0.5).word(1));
  out.record(0x33, w => w.word(3));
  out.record(0x12, w => w.word(0));
  out.record(0x1001, w => w.word(0));
  out.record(0x1002, w => w.dword(0).dword(0).dword(bounds.width * CHART_UNITS_PER_PX).dword(bounds.height * CHART_UNITS_PER_PX));
  out.record(0x1033);
  const counts: number[] = [];
  for (const [index, binding] of links.entries()) {
    if (!binding.values?.ref) return;
    const size = (ref: ChartReference) => {
      const range = CellRange.valueOf(ref.ref);
      return range.rowCount() * range.colCount();
    };
    if (kind === "bubble" && !binding.sizes?.ref) return;
    const count = size(binding.values);
    counts.push(count);
    const xCount = binding.categories?.ref ? size(binding.categories) : count;
    const bubbleSizes = kind === "bubble" ? binding.sizes : undefined;
    const sizeCount = bubbleSizes ? size(bubbleSizes) : 0;
    const tokens = [binding.title, binding.values, binding.categories, bubbleSizes].map(ref => formula(book, sheet, ref));
    if (Math.max(count, xCount, sizeCount) > MAX_XLS_SERIES_POINTS || tokens.some(token => !token)) return;
    const groupIndex = Number(index >= split);
    out.record(0x1003, w => w.word(1).word(1).word(xCount).word(count).word(1).word(sizeCount));
    group(() => {
      tokens.forEach((token, role) => {
        const literal = role === 0 && !token!.length && binding.name;
        out.record(0x1051, w => w.byte(role).byte(token!.length ? 2 : literal ? 1 : 0)
          .dword(0).word(token!.length).bytes(token!));
        if (literal) out.record(0x100d, w => w.word(0).string(literal, true));
      });
      const flags = attachedFlags(labels[index]);
      if (!circular || flags) {
        out.record(0x1006, w => w.word(0xffff).word(index).word(index).word(0));
        group(() => {
          if (circular) {
            out.record(0x100c, w => w.word(flags));
            return;
          }
          const color = format?.series?.[index]?.color ?? CHART_COLORS[index % CHART_COLORS.length];
          const rgb = parseInt(color.slice(1), 16);
          const palette = styles.color(color, 8);
          const scatter = kind === "scatter", radar = kind === "radar";
          const filled = radar && format?.radarStyle === "filled";
          const line = kind === "line" || groupIndex === 1 || (scatter && !!format?.scatterStyle) || (radar && !filled);
          const rgbBytes = [rgb >> 16, (rgb >> 8) & 255, rgb & 255, 0];
          if (line) {
            out.record(0x1007, w => w.bytes(rgbBytes).word(0).word(1).word(0).word(palette));
          } else {
            out.record(0x1007, w => w.dword(0).word(5).word(0xffff).word(0).word(0x4d));
            if (!scatter) out.record(0x100a, w => w.bytes(rgbBytes).dword(0).word(1).word(0).word(palette).word(0x4d));
          }
          if (scatter || (radar && !filled)) {
            const marker = scatter ? !["line", "smooth"].includes(format?.scatterStyle ?? "") : !format?.radarStyle;
            out.record(0x1009, w => w.bytes(rgbBytes).bytes(rgbBytes).word(marker ? 8 : 0)
              .word(marker ? 0 : 0x10).word(palette).word(palette).dword(100));
            if (scatter && format?.scatterStyle?.startsWith("smooth")) out.record(0x105d, w => w.word(1));
          }
          if (flags) out.record(0x100c, w => w.word(flags));
        });
      }
      out.record(0x1045, w => w.word(groupIndex));
    });
  }
  const writeEquations = supportsChartAnalysis(kind, grouping) && format?.series
    ? writeChartAnalysis(out, counts, format.series) : undefined;
  out.record(0x1044, w => w.word(10).word(1));
  out.record(0x1046, w => w.word(dual ? 2 : 1));
  const plot = (w: BiffWriter) => w.dword(300).dword(500).dword(3500).dword(3100);
  const chartGroup = (index: number) => {
    out.record(0x1014, w => w.bytes(new Uint8Array(16)).word(Number(circular)).word(index));
    group(() => {
      const stack = grouping === "percentStacked" ? 3 : grouping === "stacked" ? 1 : 0;
      if (circular) out.record(0x1019, w => w.word(0).word(kind === "doughnut" ? 50 : 0).word(0));
      else if (xy) out.record(0x101b, w => w.word(100).word(1).word(Number(kind === "bubble")));
      else if (kind === "radar") out.record(format?.radarStyle === "filled" ? 0x1040 : 0x103e, w => w.word(1));
      else if (kind === "bar" || kind === "column" || (combo && !index)) {
        out.record(0x1017, w => w.word(stack ? -100 : 0).word(150).word(stack * 2 + Number(kind === "bar")));
      } else out.record(kind === "area" ? 0x101a : 0x1018, w => w.word(stack));
      if (chart.legend && index === 0) {
        const pos = { b: 0, tr: 1, t: 2, r: 3, l: 4 }[format?.legendPosition ?? "t"];
        out.record(0x1015, w => w.bytes(new Uint8Array(16)).byte(pos).byte(1).word(15));
        group(() => text(0));
      }
    });
  };
  const axisParent = (secondary: boolean) => {
    out.record(0x1041, w => plot(w.word(Number(secondary))));
    group(() => {
      out.record(0x104f, w => plot(w.word(2).word(2)));
      if (!circular) {
        axis(0, secondary);
        axis(1, secondary);
        if (!secondary) text(3, format?.xAxis?.title);
        text(2, secondary ? format?.secondaryAxis?.title : format?.valueAxis?.title);
      }
      chartGroup(Number(secondary));
      if (combo && !dual) chartGroup(1);
    });
  };
  axisParent(false);
  if (dual) axisParent(true);
  text(1, chart.title);
  writeEquations?.(styles.font({}));
  writeChartLabels(out, labels, styles.font({}));
  out.record(0x1034);
  out.record(0xa);
  return out.data();
}
