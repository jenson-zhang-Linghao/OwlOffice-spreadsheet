import { CellRange } from "../../model/CellRange";
import { t } from "../../i18n/locale";
import type { LegacyChart, Sheet } from "../../model/Sheet";
import type { Workbook } from "../../model/Workbook";
import { BiffStream, CONTINUE } from "./biff";
import { BiffWriter, checkPosition } from "./BiffWriter";
import { CHART_UNITS_PER_PX, chartAnchor, writeChart } from "./writeChart";
import { chartLinks } from "./chartSource";
import { MAX_XLS_SERIES_POINTS, trendOrder, type SheetChart } from "../../model/SheetChart";
import type { WriteStyles } from "./writeStyles";

export interface LegacyNote {
  ri: number;
  ci: number;
  text: string;
  author: string;
}

interface Shape {
  drawing: Uint8Array;
  object: Uint8Array;
}

function header(w: BiffWriter, type: number, options: number, size: number) {
  return w.word(options).word(type).dword(size);
}

function shape(spid: number, kind: number, properties: number[][], anchor: Uint8Array, textbox = false) {
  const body = new BiffWriter();
  header(body, 0xf00a, (kind << 4) | 2, 8).dword(spid).dword(0xa00);
  header(body, 0xf00b, (properties.length << 4) | 3, properties.length * 6);
  for (const [id, value] of properties) body.word(id).dword(value);
  header(body, 0xf010, 0, anchor.length).bytes(anchor);
  header(body, 0xf011, 0, 0);
  // The note's ClientTextbox follows its OBJ in a separate MSODRAWING.
  return header(new BiffWriter(), 0xf004, 15, body.length + (textbox ? 8 : 0)).bytes(body.data()).data();
}

function common(w: BiffWriter, kind: number, id: number, flags: number) {
  w.word(0x15).word(18).word(kind).word(id).word(flags).dword(0).dword(0).dword(0);
}

function chartShape(anchor: Uint8Array, data: Uint8Array, id: number, spid: number): Shape {
  const drawing = shape(spid, 201, [
    [0x007f, 0x4010401], [0x00bf, 0x80008], [0x0181, 0x800004e], [0x0183, 0x800004d],
    [0x01bf, 0x110010], [0x01c0, 0x800004d], [0x01ff, 0x80008], [0x023f, 0x20000], [0x03bf, 0x80000],
  ], anchor);
  const obj = new BiffWriter();
  obj.record(0x5d, w => {
    common(w, 5, id, 0x6011);
    w.dword(0);
  });
  obj.bytes(data);
  return { drawing, object: obj.data() };
}

function noteShape(note: LegacyNote, id: number, spid: number, records: BiffWriter): Shape {
  const { ri, ci, text, author } = note;
  if (text.length > 32767) throw new Error(t("文本超过 XLS 允许的长度，无法保存。"));
  const left = Math.min(ci + 1, 252), top = Math.min(Math.max(0, ri - 1), 65530);
  const anchor = new BiffWriter().word(2).word(left).word(64).word(top).word(128)
    .word(left + 3).word(32).word(top + 5).word(128);
  const drawing = shape(spid, 202, [
    [0x0080, 0], [0x0085, 2], [0x0087, 1], [0x00bf, 0x80008], [0x0158, 0],
    [0x0180, 0], [0x0181, 0xe1ffff], [0x0183, 0x1e0000], [0x01bf, 0x100010],
    [0x01c0, 0], [0x01ff, 0x180018], [0x023f, 0x30003], [0x03bf, 0xa0002],
  ], anchor.data(), true);
  const obj = new BiffWriter();
  obj.record(0x5d, w => {
    common(w, 0x19, id, 0);
    w.word(0x0d).word(22).bytes(crypto.getRandomValues(new Uint8Array(16))).word(0).dword(0).dword(0);
  });
  obj.record(0xec, w => header(w, 0xf00d, 0, 0));
  obj.record(0x1b6, w => w.word(0x12).dword(0).dword(0).word(text.length).word(16).dword(0));
  for (let start = 0; start < text.length;) {
    let end = Math.min(start + 4111, text.length);
    if (end < text.length && /[\ud800-\udbff]/.test(text[end - 1])) end--;
    obj.record(CONTINUE, w => w.byte(1).wide(text.slice(start, end)));
    start = end;
  }
  obj.record(CONTINUE, w => w.dword(0).dword(0).word(text.length).word(0).dword(0));
  records.record(0x1c, w => w.word(ri).word(ci).word(0).word(id).string(author).byte(0));
  return { drawing, object: obj.data() };
}

// A workbook-wide Dgg allocates shape IDs in clusters of 1024. Each worksheet
// has its own Dg and root group, followed by its chart and note shapes.
export class WriteDrawings {
  private readonly clusters: [number, number][] = [];
  private count = 0;
  private total = 0;
  private maxId = 0;
  private readonly sheetIndexes = new Map<number, number>();

  constructor(private readonly book: Workbook, private readonly styles: WriteStyles, private readonly warnings: Set<string>) {
    book.sheets.forEach((s, index) => {
      if (s.xlsSourceIndex !== undefined) this.sheetIndexes.set(s.xlsSourceIndex, index);
    });
  }

  private chartData(sheet: Sheet, chart: LegacyChart, bounds?: SheetChart["bounds"]) {
    if (sheet.xlsSourceIndex === undefined || chart.references.some(link => !link.ref || !this.sheetIndexes.has(link.index))) {
      this.warnings.add(t("工作表结构已改变，部分 XLS 图表无法保留。"));
      return;
    }
    const data = chart.data.slice();
    const view = new DataView(data.buffer);
    if (bounds && chart.preview && (bounds.width !== chart.preview.bounds.width || bounds.height !== chart.preview.bounds.height)) {
      for (const record of new BiffStream(data).records(0)) {
        if (record.id !== 0x1002 || record.bytes.length !== 16) continue;
        record.view.setUint32(8, bounds.width * CHART_UNITS_PER_PX, true);
        record.view.setUint32(12, bounds.height * CHART_UNITS_PER_PX, true);
        break;
      }
    }
    let countsChanged = false;
    for (const { offset, index, ref, area, countOffset } of chart.references) {
      const range = CellRange.valueOf(ref);
      checkPosition(range.eri, range.eci);
      view.setUint16(offset, this.sheetIndexes.get(index)!, true);
      view.setUint16(offset + 2, range.sri, true);
      // Only replace the column byte. The upper byte holds the relative-reference flags.
      view.setUint8(offset + (area ? 6 : 4), range.sci);
      if (area) {
        view.setUint16(offset + 4, range.eri, true);
        view.setUint8(offset + 8, range.eci);
        const size = range.rowCount() * range.colCount();
        if (countOffset !== undefined) {
          if (size > MAX_XLS_SERIES_POINTS) throw new Error(t("XLS 图表的每个系列最多支持 32,767 个数据点。"));
          countsChanged ||= view.getUint16(countOffset, true) !== size;
          view.setUint16(countOffset, size, true);
        }
      }
    }
    if (countsChanged && chart.preview?.format?.series?.some(style => trendOrder(style) || style?.errorPercent)) {
      // Auxiliary series carry counts but no cell references of their own.
      const series: DataView[] = [];
      for (const record of new BiffStream(data).records(0)) {
        if (record.id === 0x1003) series.push(record.view);
        if (record.id !== 0x104a) continue;
        const parent = series[record.view.getUint16(0, true) - 1];
        const auxiliary = series[series.length - 1];
        if (parent?.byteLength === 12 && auxiliary?.byteLength === 12) {
          auxiliary.setUint32(4, parent.getUint32(4, true), true);
        }
      }
    }
    for (const { offset, style } of chart.fonts) view.setUint16(offset, this.styles.font(style), true);
    for (const { offset, code } of chart.formats) view.setUint16(offset, this.styles.format(code), true);
    return data;
  }

  private sameDefinition(sheet: Sheet, legacy: LegacyChart, chart: SheetChart) {
    const original = legacy.preview!;
    if (original.kind !== chart.kind || original.title !== chart.title || original.legend !== chart.legend ||
      original.grouping !== chart.grouping || original.columnCount !== chart.columnCount ||
      original.secondary !== chart.secondary || JSON.stringify(original.format) !== JSON.stringify(chart.format)) return false;
    // Compare against the current BIFF links, not the initially imported range.
    // Structural edits may already have moved them on either worksheet.
    const refs = chartLinks(chart).flatMap(item => [item.title, item.values, item.categories, item.sizes].filter(ref => !!ref));
    return refs.length === legacy.references.length && legacy.references.every((link, i) => {
      const target = this.book.sheets[this.sheetIndexes.get(link.index) ?? -1];
      return refs[i].ref === link.ref && target?.name === (refs[i].sheet ?? sheet.name);
    });
  }

  private charts(sheet: Sheet) {
    const result: Array<{ anchor: Uint8Array; data: Uint8Array }> = [];
    const current = new Map(sheet.charts.map(chart => [chart.xlsIndex, chart]));
    const generate = (chart: SheetChart, anchor: Uint8Array) => {
      const data = writeChart(this.book, sheet, chart, this.styles);
      if (data) result.push({ anchor, data });
      else this.warnings.add(t("图表"));
    };
    sheet.xlsCharts.forEach((legacy, index) => {
      let anchor = legacy.anchor;
      if (legacy.preview) {
        const chart = current.get(index);
        if (!chart) return; // Deleted, even if a new chart has reused its UI id.
        const before = legacy.preview.bounds, after = chart.bounds;
        if (before.x !== after.x || before.y !== after.y || before.width !== after.width || before.height !== after.height) {
          anchor = chartAnchor(sheet, chart, anchor[0]);
        }
        const broken = legacy.references.some(link => !link.ref || !this.sheetIndexes.has(link.index));
        if (!broken && !this.sameDefinition(sheet, legacy, chart)) {
          generate(chart, anchor);
          return;
        }
      }
      const data = this.chartData(sheet, legacy, current.get(index)?.bounds);
      if (data) result.push({ anchor, data });
    });
    for (const chart of sheet.charts) {
      if (chart.xlsIndex === undefined || !sheet.xlsCharts[chart.xlsIndex]?.preview) {
        generate(chart, chartAnchor(sheet, chart));
      }
    }
    return result;
  }

  sheet(out: BiffWriter, sheet: Sheet, notes: LegacyNote[]) {
    const charts = this.charts(sheet);
    const count = charts.length + notes.length;
    if (!count) return;
    if (count > 65535 || this.count >= 4095) throw new Error(t("记录超过 XLS 允许的长度，无法保存。"));
    const dg = ++this.count;
    const root = (this.clusters.length + 1) * 1024;
    this.total += count + 1;
    this.maxId = root + count;
    for (let n = count + 1; n > 0; n -= 1024) this.clusters.push([dg, Math.min(1024, n)]);
    const records = new BiffWriter();
    const shapes: Shape[] = [];
    for (const { anchor, data } of charts) {
      const id = shapes.length + 1;
      shapes.push(chartShape(anchor, data, id, root + id));
    }
    for (const note of notes) {
      const id = shapes.length + 1;
      shapes.push(noteShape(note, id, root + id, records));
    }
    const size = shapes.reduce((sum, part) => sum + part.drawing.length, 8 * notes.length);
    shapes.forEach(({ drawing, object }, index) => {
      out.record(0xec, w => {
        if (!index) {
          header(w, 0xf002, 15, 72 + size);
          header(w, 0xf008, dg << 4, 8).dword(count + 1).dword(root + count);
          header(w, 0xf003, 15, 48 + size);
          header(w, 0xf004, 15, 40);
          header(w, 0xf009, 1, 16).dword(0).dword(0).dword(0).dword(0);
          header(w, 0xf00a, 2, 8).dword(root).dword(5);
        }
        w.bytes(drawing);
      });
      out.bytes(object);
    });
    out.bytes(records.data());
  }

  globals(out: BiffWriter) {
    if (!this.count) return;
    const length = 16 + this.clusters.length * 8;
    const data = new BiffWriter();
    header(data, 0xf000, 15, 8 + length + 26 + 24);
    header(data, 0xf006, 0, length).dword(this.maxId + 1).dword(this.clusters.length + 1).dword(this.total).dword(this.count);
    for (const [dg, used] of this.clusters) data.dword(dg).dword(used);
    header(data, 0xf00b, 0x33, 18).word(0xbf).dword(0x80008).word(0x181).dword(0x8000009).word(0x1c0).dword(0x8000040);
    header(data, 0xf11e, 0x40, 16).dword(0x800000d).dword(0x800000c).dword(0x8000017).dword(0x100000f7);
    for (let at = 0; at < data.length; at += 8224) {
      out.record(at ? CONTINUE : 0xeb, w => w.bytes(data.data().subarray(at, at + 8224)));
    }
  }
}
