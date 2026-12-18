import { CellRange } from "../../model/CellRange";
import type { LegacyChart, Sheet } from "../../model/Sheet";
import { BOF, CONTINUE, EOF, biffCharacters, biffString, type BiffRecord, type BiffStream } from "./biff";
import type { BiffStyles } from "./biffStyles";
import type { BiffFormulaContext } from "./biffFormula";
import type { SheetSource } from "./readBiffSheet";

export const RETAINED_CHART = "部分 XLS 嵌入图表仅保留原始数据，暂不支持在线预览和编辑。";

// OfficeArt records can be split across MSODRAWING records. The client anchor
// immediately preceding ClientData belongs to the next OBJ.
function clientAnchor({ bytes, view }: BiffRecord): Uint8Array | undefined {
  let anchor: Uint8Array | undefined;
  for (let pos = 0; pos + 8 <= bytes.length;) {
    const container = (view.getUint16(pos, true) & 15) === 15;
    const type = view.getUint16(pos + 2, true);
    const size = view.getUint32(pos + 4, true);
    pos += 8;
    if (container) continue;
    if (pos + size > bytes.length) return;
    if (type === 0xf010 && size === 18) anchor = bytes.slice(pos, pos + size);
    if (type === 0xf011) return anchor;
    pos += size;
  }
}

function noteText(stream: BiffStream, txo: BiffRecord) {
  let remaining = txo.view.getUint16(10, true);
  if (remaining > 32767) return;
  let text = "";
  for (const record of stream.continued(txo).slice(1)) {
    if (!remaining) break;
    const wide = !!(record.view.getUint8(0) & 1);
    const count = (record.bytes.length - 1) / (wide ? 2 : 1);
    if (!Number.isInteger(count) || count > remaining || count === 0) return;
    text += biffCharacters(record.bytes, 1, count, wide);
    remaining -= count;
  }
  return remaining ? undefined : text;
}

interface Context {
  warnings: Set<string>;
  styles: BiffStyles;
  formulas: BiffFormulaContext;
  sources: SheetSource[];
}

export class DrawingReader {
  private anchor?: Uint8Array;
  private type = 0;
  private id = 0;
  private texts = new Map<number, string>();
  private notes: Array<{ id: number; ri: number; ci: number; author: string }> = [];

  constructor(private readonly sheet: Sheet, private readonly options: Context) {}

  read(stream: BiffStream, record: BiffRecord) {
    const { id, bytes, view } = record;
    try {
      if (id === 0xec) {
        this.anchor = clientAnchor(record);
      } else if (id === 0x5d) {
        this.type = bytes.length >= 8 && view.getUint16(0, true) === 0x15 ? view.getUint16(4, true) : 0;
        this.id = this.type ? view.getUint16(6, true) : 0;
        if (this.type !== 5 && this.type !== 0x19) this.options.warnings.add("图片及其他绘图对象");
      } else if (id === 0x1b6 && this.type === 0x19) {
        const text = noteText(stream, record);
        if (text) this.texts.set(this.id, text);
        this.type = 0;
      } else if (id === 0x1c) {
        const author = biffString(bytes, 10, view.getUint16(8, true)).text;
        this.notes.push({ ri: view.getUint16(0, true), ci: view.getUint16(2, true), id: view.getUint16(6, true), author });
      } else if (id === BOF && view.getUint16(2, true) === 0x20) {
        const chart = this.type === 5 && this.anchor ? this.chart(stream, record, this.anchor) : undefined;
        this.type = 0;
        this.anchor = undefined;
        if (chart) {
          this.sheet.xlsCharts.push(chart);
        } else this.options.warnings.add("图表");
      }
    } catch (error) {
      if (!(error instanceof RangeError)) throw error;
      this.options.warnings.add(id === BOF || id === 0xec ? "图表" : "批注");
    }
  }

  finish() {
    for (const { ri, ci, id, author } of this.notes) {
      const text = this.texts.get(id);
      if (!text || ci >= 256) {
        this.options.warnings.add("批注");
        continue;
      }
      const cell = this.sheet.rows.getCellOrNew(ri, ci);
      cell.note = text;
      if (author) cell.noteAuthor = author;
      this.sheet.rows.len = Math.max(this.sheet.rows.len, ri + 1);
      this.sheet.cols.len = Math.max(this.sheet.cols.len, ci + 1);
    }
    if (this.type === 5) this.options.warnings.add("图表");
  }

  private chart(stream: BiffStream, start: BiffRecord, anchor: Uint8Array): LegacyChart | undefined {
    const { styles, formulas, sources } = this.options;
    const references: LegacyChart["references"] = [], fonts: LegacyChart["fonts"] = [], formats: LegacyChart["formats"] = [];
    let series: number | undefined;
    let drawingStart = 0, removed = 0, beforeUnits = true;
    for (const { id, view, offset, end } of stream.records(start.end)) {
      // Desktop Excel adds a separate OfficeArt drawing before Units, even for
      // charts with no shapes. Its shape IDs belong to the original workbook.
      // Strip the drawing from rebuilt streams and rebase every saved offset.
      if (id === 0x1001 || id === 0x1002) beforeUnits = false;
      if (id === 0xec && !drawingStart && beforeUnits) drawingStart = offset;
      if (drawingStart && !removed) {
        if (id === 0xec || id === 0x1b6 || id === CONTINUE) continue;
        if (id === 0x5d && view.getUint16(0, true) === 0x15 && view.getUint16(4, true) === 6) continue;
        if (id !== 0x1001) return;
        removed = offset - drawingStart;
        // A single 80-byte OfficeArtDgContainer containing just the root
        // group carries no user content. Warn for any additional objects.
        const drawing = stream.record(drawingStart).view;
        if (removed !== 84 || drawing.byteLength !== 80 || drawing.getUint16(2, true) !== 0xf002 ||
          drawing.getUint16(10, true) !== 0xf008 || drawing.getUint32(16, true) !== 1) {
          this.options.warnings.add("图片及其他绘图对象");
        }
      }
      const at = offset + 4 - start.offset - removed;
      if (id === EOF) {
        const data = stream.slice(start.offset, end - removed);
        if (removed) data.set(stream.slice(drawingStart + removed, end), drawingStart - start.offset);
        return { data, anchor, references, fonts, formats, palette: styles.chartPalette() };
      }
      // Preserve chart records only. Never carry across controls or embedded OLE objects.
      if ([BOF, 0x5d, 0xec, 0xd3].includes(id)) return;
      if (id === 0x1026 || id === 0x1050) {
        // FontX and AlRuns both reference the workbook font table. Excel uses
        // rich-text runs for chart titles and superscripts in trend equations.
        const runs = id === 0x1050;
        const count = runs ? view.getUint16(0, true) : 1;
        if (runs && view.byteLength !== 2 + 4 * count) return;
        for (let i = 0; i < count; i++) {
          const field = runs ? 4 + 4 * i : 0;
          const font = view.getUint16(field, true);
          if (runs && i === count - 1 && !font) continue;
          const style = styles.fontStyle(font);
          if (!style.font) return;
          fonts.push({ offset: at + field, style });
        }
      }
      if (id === 0x104e || id === 0x1051) {
        const field = id === 0x104e ? 0 : 4;
        const code = styles.chartFormat(view.getUint16(field, true));
        if (code) formats.push({ offset: at + field, code });
      }
      if (id === 0x1003) series = view.byteLength === 12 ? at : undefined;
      if (id !== 0x1051) continue;
      // BRAI series labels, categories and values use indices into ExternSheet.
      const size = view.getUint16(6, true);
      if (!size) continue;
      const token = view.getUint8(8);
      if (token < 0x20 || token > 0x7f) return;
      const ptg = token & 0x1f;
      if (!((ptg === 0x1a && size === 7) || (ptg === 0x1b && size === 11)) || view.byteLength < 8 + size) return;
      const name = formulas.referenceSheets[view.getUint16(9, true)];
      const index = sources.findIndex(source => source.name === name && source.kind === 0);
      if (index < 0) return;
      const area = size === 11;
      const ri = view.getUint16(11, true), ci = view.getUint8(area ? 15 : 13);
      const range = area ? new CellRange(ri, ci, view.getUint16(13, true), view.getUint8(17)) : CellRange.cell(ri, ci);
      const field = [undefined, 6, 4, 10][view.getUint8(0)];
      const countOffset = series !== undefined && field !== undefined && range.rowCount() * range.colCount() > 1
        ? series + field : undefined;
      references.push({ offset: at + 9, index, ref: range.toString(), area, countOffset });
    }
  }
}
