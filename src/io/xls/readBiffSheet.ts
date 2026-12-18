import { storeFormulaValue } from "../../formula/Evaluator";
import { errorValue, type FormulaValue } from "../../formula/functions";
import type { Cell } from "../../model/Cell";
import { formatPlainNumber, looksLikeDateFormat } from "../../model/NumberFormat";
import { PAPERS, readPageLayout } from "../../model/PageLayout";
import { Sheet, type SheetVisibility } from "../../model/Sheet";
import { PT_TO_PX } from "../../shared/constants";
import { BIFF_ERRORS, BOF, EOF, MAX_XLS_COLS, MAX_XLS_ROWS, type BiffStream, type BiffRecord } from "./biff";
import { binaryView } from "./CompoundFile";
import { decodeBiffFormula, standaloneFormula, type BiffFormulaContext } from "./biffFormula";
import { readContinuedString } from "./biffStrings";
import { biffRange, readHyperlink, readHyperlinkTooltip, readValidation } from "./biffMetadata";
import { readBreaks } from "./printLayout";
import { CACHED_FORMULA, UNKNOWN_FORMULA, trackRecord } from "./saveCompatibility";
import { DrawingReader } from "./readDrawings";
import type { BiffStyles } from "./biffStyles";

export interface SheetSource {
  offset: number;
  kind: number;
  name: string;
  visibility: SheetVisibility;
}

interface Options {
  styles: BiffStyles;
  sources: SheetSource[];
  strings: readonly string[];
  date1904: boolean;
  formulas: BiffFormulaContext;
  warnings: Set<string>;
  skipped: number[];
}

interface FormulaCell {
  ri: number;
  ci: number;
  xf: number;
  tokens: Uint8Array;
  value: FormulaValue;
  stringResult: boolean;
  record: Uint8Array;
}

export function readBiffSheet(stream: BiffStream, source: SheetSource, options: Options): Sheet {
  const start = stream.record(source.offset);
  if (start.id !== BOF || start.view.getUint16(2, true) !== 0x0010) throw new RangeError("BIFF worksheet");
  const sheet = new Sheet(source.name);
  sheet.visibility = source.visibility;
  const reader = new SheetReader(sheet, options);
  const drawings = new DrawingReader(sheet, options);
  let nested = 0;
  let consumed = start.end;
  for (const record of stream.records(start.end)) {
    if (record.offset < consumed) continue;
    if (!nested) drawings.read(stream, record);
    if (record.id === BOF) {
      nested += 1;
      continue;
    }
    if (record.id === EOF) {
      if (nested === 0) {
        const result = reader.finish();
        drawings.finish();
        return result;
      }
      nested -= 1;
      continue;
    }
    if (nested === 0) consumed = reader.read(stream, record);
  }
  throw new RangeError("BIFF missing sheet EOF");
}

class SheetReader {
  private readonly formulas: FormulaCell[] = [];
  private readonly shared = new Map<number, Uint8Array>();
  private stringFormula?: FormulaCell;
  private readonly links: NonNullable<ReturnType<typeof readHyperlink>>[] = [];
  private readonly tooltips = new Map<number, string>();
  private freeze?: [number, number];
  private frozen = false;
  private fitToPage = false;

  constructor(private readonly sheet: Sheet, private readonly options: Options) {}

  read(stream: BiffStream, record: BiffRecord): number {
    const { id, bytes, view } = record;
    trackRecord(this.options.skipped, id, false);
    switch (id) {
      case 0x14: case 0x15: case 0x83: case 0x84:
        if (bytes.length <= 8224) this.sheet.xlsPrintRecords[id] = bytes.slice();
        break;
      case 0x1a: case 0x1b:
        readBreaks(this.sheet, record, this.options.warnings);
        break;
      case 0x2a: this.sheet.pageLayout.printHeadings = !!view.getUint16(0, true); break;
      case 0x2b: this.sheet.pageLayout.printGridLines = !!view.getUint16(0, true); break;
      case 0x81: this.fitToPage = !!(view.getUint16(0, true) & 0x100); break;
      case 0x26: case 0x27: case 0x28: case 0x29: {
        const side = (["left", "right", "top", "bottom"] as const)[id - 0x26];
        const margin = view.getFloat64(0, true) * 96;
        if (Number.isFinite(margin) && margin >= 0) this.sheet.pageLayout.margins[side] = margin;
        break;
      }
      case 0xa1: {
        const layout = this.sheet.pageLayout;
        const flags = view.getUint16(10, true);
        if (!(flags & 4)) {
          const paper = PAPERS.find(p => p.excel === view.getUint16(0, true));
          if (paper) layout.paper = paper.id;
          if (!(flags & 0x40)) layout.orientation = flags & 2 ? "portrait" : "landscape";
          const scale = view.getUint16(2, true);
          if (scale) layout.scale = scale / 100;
        }
        if (this.fitToPage) {
          layout.fitWidth = view.getUint16(6, true);
          layout.fitHeight = view.getUint16(8, true);
        }
        break;
      }
      case 0x0200:
        this.grow(view.getUint32(4, true), view.getUint16(10, true));
        break;
      case 0x0208: this.row(view); break;
      case 0x007d: this.columns(view); break;
      case 0x00e5: this.merge(view); break;
      case 0x00fd: {
        const value = this.options.strings[view.getUint32(6, true)];
        if (value === undefined) throw new RangeError("BIFF shared string index");
        this.recordCell(view, value);
        break;
      }
      case 0x0204: {
        const parts = stream.continued(record);
        this.recordCell(view, readContinuedString(parts, 6));
        return parts.at(-1)!.end;
      }
      case 0x0203: this.recordCell(view, view.getFloat64(6, true)); break;
      case 0x027e: this.recordCell(view, rkNumber(view.getInt32(6, true))); break;
      case 0x0205: {
        const value = view.getUint8(6);
        this.recordCell(view, view.getUint8(7) ? errorValue(BIFF_ERRORS[value] ?? "#VALUE!") : value !== 0);
        break;
      }
      case 0x0201: this.recordCell(view, null); break;
      case 0x00bd: this.multiple(view, true); break;
      case 0x00be: this.multiple(view, false); break;
      case 0x0006: this.formula(record); break;
      case 0x0207: {
        const parts = stream.continued(record);
        if (this.stringFormula) this.stringFormula.value = readContinuedString(parts);
        this.stringFormula = undefined;
        return parts.at(-1)!.end;
      }
      case 0x04bc: {
        const size = view.getUint16(8, true);
        if (10 + size > bytes.length) throw new RangeError("BIFF shared formula");
        this.shared.set(cellKey(view.getUint16(0, true), view.getUint8(4)), bytes.subarray(10, 10 + size));
        break;
      }
      case 0x023e: {
        const flags = view.getUint16(0, true);
        this.frozen = Boolean(flags & 8);
        this.sheet.pageLayout.showGridLines = Boolean(flags & 2);
        this.sheet.pageLayout.showHeadings = Boolean(flags & 4);
        this.sheet.showFormulas = Boolean(flags & 1);
        break;
      }
      case 0x0041:
        this.freeze = [view.getUint16(2, true), view.getUint16(0, true)];
        break;
      case 0x01b8: {
        const link = readHyperlink(record);
        if (link) this.links.push(link);
        else this.options.warnings.add("部分超链接");
        break;
      }
      case 0x0800: {
        const { range, tooltip } = readHyperlinkTooltip(record);
        this.tooltips.set(cellKey(range.sri, range.sci), tooltip);
        break;
      }
      case 0x01be: {
        const validation = readValidation(record, this.options.formulas);
        if (validation) this.sheet.dataValidations.push(validation);
        else this.options.warnings.add("部分数据验证");
        break;
      }
      case 0x01b0: this.options.warnings.add("条件格式"); break;
      case 0x009e: this.options.warnings.add("自动筛选规则"); break;
      case 0x00b0: this.options.warnings.add("数据透视表"); break;
      case 0x0012: if (view.getUint16(0, true)) this.sheet.protection.sheet = "1"; break;
      case 0x0013: {
        const password = view.getUint16(0, true);
        if (password) this.sheet.protection.password = password.toString(16).toUpperCase().padStart(4, "0");
        break;
      }
      case 0x0063: if (view.getUint16(0, true)) this.sheet.protection.objects = "1"; break;
      case 0x00dd: if (view.getUint16(0, true)) this.sheet.protection.scenarios = "1"; break;
    }
    return record.end;
  }

  finish(): Sheet {
    for (const cell of this.formulas) {
      let tokens: Uint8Array | undefined = cell.tokens;
      if (tokens[0] === 0x01 && tokens.length === 5) {
        const ref = binaryView(tokens);
        tokens = this.shared.get(cellKey(ref.getUint16(1, true), ref.getUint16(3, true)));
      }
      let cached = false;
      const formula = tokens && decodeBiffFormula(tokens, cell, this.options.formulas, () => { cached = true; });
      this.cell(cell.ri, cell.ci, cell.xf, cell.value, formula);
      if (!formula) {
        this.options.warnings.add(UNKNOWN_FORMULA);
        const target = this.sheet.rows.getCellOrNew(cell.ri, cell.ci);
        target.xlsResultOnly = this.sheet.name + "!" + cellKey(cell.ri, cell.ci);
        if (!this.options.date1904 && tokens === cell.tokens && cell.record.length === 22 + tokens.length
          && !(cell.record[14] & 8) && (!cell.stringResult || typeof cell.value === "string") && standaloneFormula(tokens)) {
          this.sheet.xlsLocalFormulas.set(cellKey(cell.ri, cell.ci), {
            origin: target.xlsResultOnly, body: cell.record.slice(6), text: target.text, value: target.value,
            stringResult: typeof cell.value === "string" ? cell.value : undefined,
          });
        }
      } else if (cached) {
        this.options.warnings.add(CACHED_FORMULA);
        const target = this.sheet.rows.getCellOrNew(cell.ri, cell.ci);
        target.cachedFormula = target.text;
      }
    }
    for (const { range, link, label } of this.links) {
      this.grow(range.eri + 1, range.eci + 1);
      const cell = this.sheet.rows.getCellOrNew(range.sri, range.sci);
      cell.hyperlink = link;
      cell.hyperlinkTooltip = this.tooltips.get(cellKey(range.sri, range.sci));
      if (!cell.text) cell.text = label || link;
    }
    this.sheet.pageLayout = readPageLayout(this.sheet.pageLayout);
    if (this.frozen && this.freeze) this.sheet.setFreeze(...this.freeze);
    return this.sheet;
  }

  private grow(rowCount: number, colCount: number): void {
    if (rowCount > MAX_XLS_ROWS || colCount > MAX_XLS_COLS) throw new RangeError("BIFF sheet dimensions");
    this.sheet.rows.len = Math.max(this.sheet.rows.len, rowCount);
    this.sheet.cols.len = Math.max(this.sheet.cols.len, colCount);
  }

  private row(view: DataView): void {
    const index = view.getUint16(0, true);
    const flags = view.getUint8(12);
    const height = view.getUint16(6, true) & 0x7fff;
    if (flags & 32) this.sheet.rows.setHidden(index, true);
    if (height && (flags & 96 || height !== 300)) this.sheet.rows.setHeight(index, Math.round(height * PT_TO_PX / 20));
    this.grow(index + 1, 0);
  }

  private columns(view: DataView): void {
    const start = view.getUint16(0, true);
    const end = Math.min(MAX_XLS_COLS - 1, view.getUint16(2, true));
    if (start > end) return;
    const width = view.getUint16(4, true) / 256;
    const hidden = Boolean(view.getUint16(8, true) & 1);
    for (let index = start; index <= end; index++) {
      this.sheet.cols.setWidth(index, Math.max(1, Math.round(width * 8)));
      if (hidden) this.sheet.cols.setHidden(index, true);
    }
    this.grow(0, end + 1);
  }

  private merge(view: DataView): void {
    const count = view.getUint16(0, true);
    if (2 + count * 8 > view.byteLength) throw new RangeError("BIFF merge count");
    for (let i = 0; i < count; i++) {
      const offset = 2 + i * 8;
      const range = biffRange(view, offset);
      this.grow(range.eri + 1, range.eci + 1);
      if (!range.multiple()) continue;
      this.sheet.merges.add(range);
      this.sheet.rows.getCellOrNew(range.sri, range.sci).merge = [range.rowCount() - 1, range.colCount() - 1];
    }
  }

  private recordCell(view: DataView, value: FormulaValue): void {
    this.cell(view.getUint16(0, true), view.getUint16(2, true), view.getUint16(4, true), value);
  }

  private multiple(view: DataView, numeric: boolean): void {
    const ri = view.getUint16(0, true);
    const start = view.getUint16(2, true);
    const end = view.getUint16(view.byteLength - 2, true);
    const width = numeric ? 6 : 2;
    if (end < start || 6 + (end - start + 1) * width !== view.byteLength) throw new RangeError("BIFF multiple cells");
    for (let ci = start; ci <= end; ci++) {
      const offset = 4 + (ci - start) * width;
      this.cell(ri, ci, view.getUint16(offset, true), numeric ? rkNumber(view.getInt32(offset + 2, true)) : null);
    }
  }

  private formula({ bytes, view }: BiffRecord): void {
    const length = view.getUint16(20, true);
    if (22 + length > bytes.length) throw new RangeError("BIFF formula length");
    const special = view.getUint16(12, true) === 0xffff;
    const kind = view.getUint8(6);
    const raw = view.getUint8(8);
    const value = !special ? view.getFloat64(6, true) : kind === 1 ? raw !== 0
      : kind === 2 ? errorValue(BIFF_ERRORS[raw] ?? "#VALUE!") : null;
    const cell: FormulaCell = {
      ri: view.getUint16(0, true), ci: view.getUint16(2, true), xf: view.getUint16(4, true),
      record: bytes, tokens: bytes.subarray(22, 22 + length), value, stringResult: special && kind === 0,
    };
    this.formulas.push(cell);
    this.stringFormula = cell.stringResult ? cell : undefined;
  }

  private cell(ri: number, ci: number, xf: number, value: FormulaValue, formula?: string): void {
    this.grow(ri + 1, ci + 1);
    const style = this.options.styles.cell(xf, !formula && typeof value === "string");
    const cell: Cell = style === undefined ? {} : { style };
    if (typeof value === "number") {
      if (!Number.isFinite(value)) throw new RangeError("BIFF numeric cell");
      if (this.options.date1904 && looksLikeDateFormat(this.options.styles.numberFormat(style))) value += 1462;
    }
    if (formula) {
      cell.text = `=${formula}`;
      storeFormulaValue(cell, value);
    } else if (typeof value === "number") {
      cell.text = formatPlainNumber(value);
      cell.value = value;
    } else if (typeof value === "string") {
      cell.text = value;
    } else if (value !== null) {
      storeFormulaValue(cell, value);
      cell.text = String(cell.value);
    }
    const merge = this.sheet.rows.getCell(ri, ci)?.merge;
    if (merge) cell.merge = merge;
    if (cell.text || cell.style !== undefined || merge) this.sheet.rows.setCell(ri, ci, cell);
  }
}

const rkBuffer = new DataView(new ArrayBuffer(8));

function rkNumber(data: number): number {
  let value: number;
  if (data & 2) value = data >> 2;
  else {
    rkBuffer.setInt32(4, data & ~3, true);
    value = rkBuffer.getFloat64(0, true);
  }
  return data & 1 ? value / 100 : value;
}

function cellKey(ri: number, ci: number): number {
  return ri * MAX_XLS_COLS + ci;
}
