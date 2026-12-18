import { t } from "../../i18n/locale";
import { CellRange } from "../../model/CellRange";
import { parsePrintArea, type PageLayout, type RepeatBand } from "../../model/PageLayout";
import type { Sheet } from "../../model/Sheet";
import { MAX_XLS_COLS, MAX_XLS_ROWS, type BiffRecord } from "./biff";
import { BiffWriter, checkPosition } from "./BiffWriter";
import { binaryView } from "./CompoundFile";

const AREA = 6, TITLES = 7;
const LAST_ROW = MAX_XLS_ROWS - 1, LAST_COL = MAX_XLS_COLS - 1;
const HORIZONTAL = 0x1b, VERTICAL = 0x1a;
const PRINT_WARNING = "部分打印区域或打印标题使用了不支持的引用，重建 XLS 时可能丢失。";
const BREAK_WARNING = "部分分页符范围无法完整显示，重建 XLS 时可能丢失。";

export interface PrintName {
  kind: typeof AREA | typeof TITLES;
  scope: number;
  tokens: Uint8Array;
  builtin: boolean;
}

export function printNameKind(name: string, builtin: boolean) {
  if (builtin && name === "\x06") return AREA;
  if (builtin && name === "\x07") return TITLES;
  const text = name.toLowerCase();
  if (text === "_xlnm.print_area" || (builtin && text === "print_area")) return AREA;
  if (text === "_xlnm.print_titles" || (builtin && text === "print_titles")) return TITLES;
}

// Accept only static absolute references on the owning sheet. Unions use
// postfix notation and may be wrapped in PtgMemFunc and PtgParen.
function rangesFor(tokens: Uint8Array, owner: string, references: readonly (string | undefined)[]) {
  const view = binaryView(tokens);
  const ranges: CellRange[] = [];
  let pos = 0, depth = 0;
  const word = () => { const at = pos; pos += 2; return view.getUint16(at, true); };
  try {
    while (pos < tokens.length) {
      const raw = tokens[pos++];
      if (raw >= 0x80) return;
      const token = raw >= 0x20 ? (raw & 0x1f) | 0x20 : raw;
      if (token === 0x29) {
        const size = word();
        if (!size || pos + size > tokens.length) return;
        continue;
      }
      if (token === 0x15 && depth) continue;
      if (token === 0x10 && depth >= 2) { depth--; continue; }
      const area = token === 0x25 || token === 0x3b;
      if (!area && token !== 0x24 && token !== 0x3a) return;
      if ((token === 0x3b || token === 0x3a) && references[word()] !== owner) return;
      const top = word(), bottom = area ? word() : top;
      const left = word(), right = area ? word() : left;
      // Column high bits encode relativity. Never interpret offsets as addresses.
      if (top > bottom || left > right || right > LAST_COL) return;
      ranges.push(new CellRange(top, left, bottom, right));
      depth++;
    }
  } catch (error) {
    if (!(error instanceof RangeError)) throw error;
    return;
  }
  return depth === 1 ? ranges : undefined;
}

function titles(ranges: CellRange[]) {
  let repeatRows: RepeatBand | undefined, repeatColumns: RepeatBand | undefined;
  for (const { sri, eri, sci, eci } of ranges) {
    if (sri === 0 && eri === LAST_ROW && !repeatColumns) repeatColumns = [sci, eci];
    else if (sci === 0 && eci === LAST_COL && !repeatRows) repeatRows = [sri, eri];
    else return;
  }
  return { repeatRows, repeatColumns };
}

export function applyPrintNames(sheets: Sheet[], names: PrintName[], references: readonly (string | undefined)[], warnings: Set<string>) {
  const owners = new Map(sheets.map(sheet => [sheet.xlsSourceIndex, sheet]));
  // Some producers write both a native built-in and an _xlnm alias.
  // Resolve just one per sheet and type, preferring the native definition.
  const selected = new Map<string, PrintName>();
  for (const name of names) {
    const key = name.scope + ":" + name.kind;
    if (!selected.get(key)?.builtin) selected.set(key, name);
  }
  for (const { scope, kind, tokens } of selected.values()) {
    const sheet = owners.get(scope - 1);
    const ranges = sheet && rangesFor(tokens, sheet.name, references);
    if (!sheet || !ranges) { warnings.add(PRINT_WARNING); continue; }
    if (kind === AREA) {
      sheet.pageLayout.printAreas = [...new Set(ranges.map(range => range.toString()))];
      for (const range of ranges) {
        sheet.rows.len = Math.max(sheet.rows.len, range.eri + 1);
        sheet.cols.len = Math.max(sheet.cols.len, range.eci + 1);
      }
    } else {
      const bands = titles(ranges);
      if (!bands) { warnings.add(PRINT_WARNING); continue; }
      Object.assign(sheet.pageLayout, bands);
      if (bands.repeatRows) sheet.rows.len = Math.max(sheet.rows.len, bands.repeatRows[1] + 1);
      if (bands.repeatColumns) sheet.cols.len = Math.max(sheet.cols.len, bands.repeatColumns[1] + 1);
    }
  }
}

export function writePrintNames(out: BiffWriter, sheet: Sheet, index: number) {
  const layout = sheet.pageLayout;
  function write(kind: number, ranges: CellRange[]) {
    if (!ranges.length) return;
    const code = new BiffWriter();
    for (const [i, range] of ranges.entries()) {
      // One internal ExternSheet entry per sheet, in current tab order.
      code.byte(0x3b).word(index).range(range);
      if (i) code.byte(0x10);
    }
    const tokens = ranges.length === 1 ? code.data()
      : new BiffWriter().byte(0x29).word(code.length).bytes(code.data()).byte(0x15).data();
    out.record(0x18, w => w.word(0x20).byte(0).byte(1).word(tokens.length).word(0).word(index + 1)
      .dword(0).byte(0).byte(kind).bytes(tokens));
  }
  write(AREA, layout.printAreas.map(ref => {
    const range = parsePrintArea(ref);
    if (!range) throw new Error(t("工作表“{0}”的打印区域无效。", sheet.name));
    return range;
  }));
  const bands: CellRange[] = [];
  const { repeatColumns: cols, repeatRows: rows } = layout;
  if (cols) bands.push(new CellRange(0, cols[0], LAST_ROW, cols[1]));
  if (rows) bands.push(new CellRange(rows[0], 0, rows[1], LAST_COL));
  for (const band of bands) checkPosition(band.sri, band.sci);
  write(TITLES, bands);
}

export function readBreaks(sheet: Sheet, { id, view }: BiffRecord, warnings: Set<string>) {
  const row = id === HORIZONTAL;
  const count = view.getUint16(0, true);
  if (view.byteLength !== 2 + count * 6 || count > (row ? 1026 : 255)) {
    warnings.add(BREAK_WARNING);
    return;
  }
  for (let i = 0; i < count; i++) {
    const offset = 2 + i * 6;
    const at = view.getUint16(offset, true);
    const first = view.getUint16(offset + 2, true), last = view.getUint16(offset + 4, true);
    if (!at || at > (row ? LAST_ROW : LAST_COL) || first || last !== (row ? LAST_COL : LAST_ROW)) {
      // A partial break must not silently split every other print area.
      warnings.add(BREAK_WARNING);
      continue;
    }
    (row ? sheet.pageLayout.rowBreaks : sheet.pageLayout.columnBreaks).push(at);
    const axis = row ? sheet.rows : sheet.cols;
    axis.len = Math.max(axis.len, at + 1);
  }
}

export function writeBreaks(out: BiffWriter, layout: PageLayout) {
  for (const row of [true, false]) {
    const positions = [...new Set(row ? layout.rowBreaks : layout.columnBreaks)].sort((a, b) => a - b);
    if (!positions.length) continue;
    if (positions.length > (row ? 1026 : 255)) throw new Error(t("XLS 每张工作表最多支持 1,026 个水平分页符和 255 个垂直分页符。"));
    out.record(row ? HORIZONTAL : VERTICAL, w => {
      w.word(positions.length);
      for (const at of positions) {
        if (!Number.isInteger(at) || at <= 0 || at > (row ? LAST_ROW : LAST_COL)) {
          throw new Error(t("分页符位置超出 XLS 的行列范围。"));
        }
        w.word(at).word(0).word(row ? LAST_COL : LAST_ROW);
      }
    });
  }
}
