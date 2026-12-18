import { t } from "../../i18n/locale";
import type { Cell } from "../../model/Cell";
import type { CellRange } from "../../model/CellRange";
import { isTextFormat } from "../../model/NumberFormat";
import { PAPERS } from "../../model/PageLayout";
import type { LegacyFormula, Sheet } from "../../model/Sheet";
import type { Workbook } from "../../model/Workbook";
import { xy2expr } from "../../shared/alphabet";
import { PT_TO_PX } from "../../shared/constants";
import { EOF } from "./biff";
import { BiffWriter, checkPosition } from "./BiffWriter";
import { writeCompoundFile } from "./writeCompoundFile";
import { errorCode, writeFormula } from "./writeFormula";
import { hyperlink, references, validations } from "./writeMetadata";
import { writeBreaks } from "./printLayout";
import { patchXlsValues } from "./patchValues";
import { CACHED_FORMULA, PRINT_RECORDS, REQUIRE_REFRESH, UNKNOWN_FORMULA, lostFormulaWarning, rebuildWarnings, sheetWarnings } from "./saveCompatibility";
import { WriteDrawings, type LegacyNote } from "./writeDrawings";
import { legacyThreadText } from "../xlsx/threadedComments";
import { WriteStyles } from "./writeStyles";

const flag = (value?: string) => Number(value === "1" || value === "true");

export function writeXlsWorkbook(book: Workbook, warn?: (items: string[]) => void): ArrayBuffer {
  const patched = patchXlsValues(book);
  if (patched) {
    if (patched.recalculate && book.importWarnings.some(item => item === UNKNOWN_FORMULA || item === CACHED_FORMULA)) warn?.([t(REQUIRE_REFRESH)]);
    return patched.bytes;
  }
  const writer = new WorkbookStream(book);
  const bytes = writer.write();
  if (writer.warnings.size) warn?.([...writer.warnings]);
  return writeCompoundFile(bytes);
}

class WorkbookStream {
  readonly warnings: Set<string>;
  private readonly styles: WriteStyles;
  private readonly drawings: WriteDrawings;
  private readonly strings = new Map<string, number>();
  private stringCount = 0;

  constructor(private readonly book: Workbook) {
    this.warnings = rebuildWarnings(book);
    const palette = book.sheets.find(sheet => sheet.xlsCharts.length)?.xlsCharts[0].palette;
    this.styles = new WriteStyles(palette);
    this.drawings = new WriteDrawings(book, this.styles, this.warnings);
  }

  write() {
    const book = this.book;
    const sheets = book.sheets.map((sheet, i) => this.worksheet(sheet, i === book.activeIndex));
    const out = new BiffWriter();
    out.bof(5);
    out.record(0xe1, w => w.word(1200));
    out.record(0xc1, w => w.word(0));
    out.record(0xe2);
    out.record(0x5c, w => w.word(0).byte(0).bytes(new Uint8Array(109).fill(32)));
    if (book.readOnlyRecommended || book.writeReserved) {
      const password = parseInt(book.fileSharing.reservationPassword ?? "0", 16);
      out.record(0x5b, w => {
        w.word(Number(book.readOnlyRecommended)).word(password);
        if (password) w.string(book.fileSharing.userName ?? "");
        else w.word(0);
      });
    }
    out.record(0x42, w => w.word(1200));
    out.record(0x161, w => w.word(0));
    out.record(0x13d, w => book.sheets.forEach((_, i) => w.word(i + 1)));
    out.record(0x19, w => w.word(flag(book.protection.lockWindows)));
    out.record(0x12, w => w.word(flag(book.protection.lockStructure)));
    out.record(0x13, w => w.word(parseInt(book.protection.workbookPassword ?? "0", 16)));
    out.record(0x3d, w => w.word(0).word(0).word(16000).word(9000).word(0x38).word(book.activeIndex)
      .word(Math.max(0, book.sheets.findIndex(s => s.visibility === "visible"))).word(1).word(600));
    for (const [id, value] of [[0x40,0],[0x8d,0],[0x22,0],[0x0e,1],[0x1b7,0],[0xda,0]]) {
      out.record(id, w => w.word(value));
    }
    this.styles.write(out);
    const offsets = book.sheets.map(sheet => {
      const at = out.length + 4;
      out.record(0x85, w => w.dword(0).byte(sheet.visibility === "veryHidden" ? 2 : sheet.visibility === "hidden" ? 1 : 0)
        .byte(0).string(sheet.name, true));
      return at;
    });
    out.record(0x8c, w => w.word(1).word(1));
    references(out, book);
    this.drawings.globals(out);
    if (this.strings.size) out.strings(this.strings.keys(), [this.stringCount, this.strings.size]);
    out.record(EOF);
    sheets.forEach(({ stream, pointers }, i) => {
      out.patch(offsets[i], out.length);
      for (const [at, target] of pointers) stream.patch(at, out.length + target);
      out.bytes(stream.data());
    });
    return out.data();
  }

  private worksheet(sheet: Sheet, selected: boolean) {
    sheetWarnings(sheet, this.warnings);
    let lostCount = 0;
    const examples: number[] = [];
    if (sheet.images.list().length || sheet.pageLayout.background) this.warnings.add(t("图片及其他绘图对象"));
    if (sheet.conditionalRules.length) this.warnings.add(t("条件格式"));
    if (sheet.styledTables.length || sheet.autoFilter.active()) this.warnings.add(t("表格样式和自动筛选规则"));
    const out = new BiffWriter();
    const pointers = new Map<number, number>();
    const rows: number[] = [];
    let minCol = 256, maxCol = -1;
    sheet.rows.each((ri, row) => {
      if (!row.cells && !row.height && !row.hidden) return;
      checkPosition(ri, 0);
      rows.push(ri);
      for (const key of Object.keys(row.cells ?? {})) {
        const ci = Number(key);
        checkPosition(ri, ci);
        minCol = Math.min(minCol, ci);
        maxCol = Math.max(maxCol, ci);
      }
    });
    rows.sort((a, b) => a - b);
    const start = rows[0] ?? 0, end = rows.length ? rows[rows.length - 1] + 1 : 0;
    const groups = Math.ceil((end - start) / 32);
    out.bof(0x10);
    const index = out.length + 4;
    out.record(0x20b, w => w.dword(0).dword(start).dword(end).dword(0).bytes(new Uint8Array(4 * groups)));
    out.record(0x0d, w => w.word(1));
    out.record(0x0c, w => w.word(100));
    out.record(0x0f, w => w.word(1));
    out.record(0x11, w => w.word(0));
    out.record(0x10, w => w.double(0.001));
    out.record(0x5f, w => w.word(1));
    const layout = sheet.pageLayout;
    out.record(0x2a, w => w.word(Number(layout.printHeadings)));
    out.record(0x2b, w => w.word(Number(layout.printGridLines)));
    out.record(0x82, w => w.word(1));
    out.record(0x225, w => w.word(0).word(300));
    out.record(0x81, w => w.word(0x04c1 | (layout.fitWidth || layout.fitHeight ? 0x100 : 0)));
    writeBreaks(out, layout);
    for (const id of PRINT_RECORDS) {
      const record = sheet.xlsPrintRecords[id];
      if (record) out.record(id, w => w.bytes(record));
    }
    for (const [i, side] of (["left","right","top","bottom"] as const).entries()) {
      out.record(0x26 + i, w => w.double(layout.margins[side] / 96));
    }
    out.record(0xa1, w => w.word(PAPERS.find(p => p.id === layout.paper)?.excel ?? 9)
      .word(Math.round(layout.scale * 100)).word(1).word(layout.fitWidth).word(layout.fitHeight)
      .word(layout.orientation === "portrait" ? 2 : 0).word(300).word(300).double(0.3).double(0.3).word(1));
    if (sheet.protected) {
      out.record(0x12, w => w.word(1));
      out.record(0x13, w => w.word(parseInt(sheet.protection.password ?? "0", 16)));
      out.record(0x63, w => w.word(flag(sheet.protection.objects)));
      out.record(0xdd, w => w.word(flag(sheet.protection.scenarios)));
    }
    pointers.set(index + 12, out.length);
    out.record(0x55, w => w.word(8));
    for (const [ci, col] of [...sheet.cols.snapshot()].sort(([a],[b]) => a - b)) {
      checkPosition(0, ci);
      const width = Math.round(sheet.cols.getWidth(ci) * 32);
      if (width > 65535) throw new Error(t("列宽超过 XLS 的限制。"));
      out.record(0x7d, w => w.word(ci).word(ci).word(width).word(15).word(col.hidden ? 3 : 2).word(0));
    }
    out.record(0x200, w => w.dword(start).dword(end).word(maxCol < 0 ? 0 : minCol).word(maxCol + 1).word(0));

    const notes: LegacyNote[] = [];
    const links = new BiffWriter();
    const xf = new Map<number, number>();
    let next = 0;
    for (let group = 0; group < groups; group++) {
      const first = next;
      while (next < rows.length && rows[next] < start + 32 * (group + 1)) next++;
      const block = rows.slice(first, next);
      const rowStart = out.length;
      for (const ri of block) {
        const row = sheet.rows.get(ri)!;
        const cols = Object.keys(row.cells ?? {}).map(Number);
        const height = Math.round((row.height ?? 20) * 20 / PT_TO_PX);
        if (height > 8190) throw new Error(t("行高超过 XLS 的限制。"));
        out.record(0x208, w => w.word(ri).word(cols[0] ?? 0).word((cols.at(-1) ?? -1) + 1).word(height)
          .dword(0).dword(0x100 | (row.hidden ? 32 : 0) | (row.height !== undefined ? 64 : 0)));
      }
      let previous = rowStart + 20;
      const distances: number[] = [];
      for (const ri of block) {
        const cells = sheet.rows.get(ri)?.cells;
        if (!cells || !Object.keys(cells).length) continue;
        distances.push(out.length - previous);
        previous = out.length;
        for (const [key, cell] of Object.entries(cells)) {
          const ci = Number(key);
          let raw: LegacyFormula | undefined;
          if (cell.xlsResultOnly) {
            const key = ri * 256 + ci;
            const entry = sheet.xlsLocalFormulas.get(key);
            if (entry && entry.origin === cell.xlsResultOnly && entry.text === cell.text && entry.value === cell.value) {
              raw = entry;
            } else {
              lostCount++;
              if (examples.length < 5) examples.push(key);
            }
          }
          if (cell.cachedFormula && cell.cachedFormula === cell.text) this.warnings.add(t(REQUIRE_REFRESH));
          if (cell.hyperlink) hyperlink(links, ri, ci, cell.hyperlink, cell.hyperlinkTooltip);
          if (cell.comment) this.warnings.add(t("串式批注将保存为普通注释。"));
          const note = cell.comment ? legacyThreadText(cell.comment) : cell.note;
          if (note) notes.push({ ri, ci, text: note, author: cell.comment?.root.author.name || cell.noteAuthor || "OwlOffice" });
          if (cell.style !== undefined && !xf.has(cell.style)) xf.set(cell.style, this.styles.index(sheet.styles[cell.style] ?? {}));
          this.cell(out, sheet, ri, ci, cell, cell.style === undefined ? 15 : xf.get(cell.style)!, raw);
        }
      }
      pointers.set(index + 16 + group * 4, out.length);
      const distance = out.length - rowStart;
      out.record(0xd7, w => {
        w.dword(distance);
        for (const value of distances) {
          if (value > 65535) break;
          w.word(value);
        }
      });
    }
    if (lostCount) this.warnings.add(lostFormulaWarning(sheet, lostCount, examples));
    this.drawings.sheet(out, sheet, notes);
    const [r, c] = sheet.freeze;
    checkPosition(r, c);
    const flags = 0xb0 | (selected ? 0x600 : 0) | (r || c ? 0x108 : 0) | (layout.showHeadings ? 4 : 0)
      | (layout.showGridLines ? 2 : 0) | Number(sheet.showFormulas);
    out.record(0x23e, w => w.word(flags).word(0).word(0).dword(64).dword(0).dword(0));
    if (r || c) out.record(0x41, w => w.word(c).word(r).word(r).word(c).word(!r ? 1 : !c ? 2 : 0));
    out.record(0x1d, w => w.byte(3).word(0).word(0).word(0).word(1).dword(0).word(0));
    const merges: CellRange[] = [];
    sheet.merges.forEach(range => merges.push(range));
    for (let i = 0; i < merges.length; i += 1027) {
      const group = merges.slice(i, i + 1027);
      out.record(0xe5, w => {
        w.word(group.length);
        for (const range of group) w.range(range);
      });
    }
    out.bytes(links.data());
    validations(out, this.book, sheet);
    out.record(EOF);
    return { stream: out, pointers };
  }

  private cell(out: BiffWriter, sheet: Sheet, ri: number, ci: number, cell: Cell, xf: number, raw?: LegacyFormula) {
    const head = (w: BiffWriter) => w.word(ri).word(ci).word(xf);
    if (raw) {
      this.warnings.add(t(REQUIRE_REFRESH));
      // Reuse the cached result and token bytes. Regenerate the XF and
      // recalculation flags instead of carrying a stale calculation chain.
      out.record(6, w => head(w).bytes(raw.body.subarray(0, 8)).word(2).dword(0).bytes(raw.body.subarray(14)));
      if (raw.stringResult !== undefined) out.strings([raw.stringResult]);
      return;
    }
    const text = cell.text ?? String(cell.value ?? "");
    const literal = isTextFormat(sheet.cellNumberFormat(cell));
    const bool = cell.formulaResult === "boolean", error = cell.formulaResult === "error";
    const special = () => error ? errorCode(String(cell.value)) : Number(cell.value === "TRUE");
    if (!literal && text.startsWith("=")) {
      const code = writeFormula(this.book, sheet.name, text, sheet.name + "!" + xy2expr(ci, ri),
        false, undefined, cell.cachedFormula === text);
      const string = cell.formulaResult === "text" && cell.value !== "";
      out.record(6, w => {
        head(w);
        if (typeof cell.value === "number" && Number.isFinite(cell.value)) w.double(cell.value);
        else w.word(string ? 0 : bool ? 1 : error ? 2 : 3).word(special()).word(0).word(0xffff);
        w.word(2).dword(0).word(code.length).bytes(code);
      });
      if (string) out.strings([String(cell.value)]);
    } else if (!literal && (bool || error)) {
      out.record(0x205, w => head(w).byte(special()).byte(Number(error)));
    } else if (!text) {
      out.record(0x201, head);
    } else {
      const number = typeof cell.value === "number" ? cell.value : Number(text);
      if (!literal && text.trim() && Number.isFinite(number)) {
        out.record(0x203, w => head(w).double(number));
      } else {
        if (!this.strings.has(text)) this.strings.set(text, this.strings.size);
        this.stringCount++;
        out.record(0xfd, w => head(w).dword(this.strings.get(text)!));
      }
    }
  }
}
