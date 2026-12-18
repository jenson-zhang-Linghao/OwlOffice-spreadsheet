import type { Cell } from "../../model/Cell";
import type { Sheet } from "../../model/Sheet";
import type { Workbook } from "../../model/Workbook";
import { isTextFormat } from "../../model/NumberFormat";
import { WorkbookWriter } from "../json/WorkbookWriter";
import { BiffStream, BOF, EOF, type BiffRecord } from "./biff";
import { patchSharedStrings } from "./biffStrings";
import { CompoundFile } from "./CompoundFile";
import { readWorkbookStream } from "./readXlsWorkbook";

type Change = { value: number; formula: boolean } | { value: string };
interface Labels {
  uses: Uint8Array;
  total: number;
  edits: Map<number, string>;
}
type Changes = Map<number, Change>;

// Compare the same fields that travel between the worker and the editor.
// No hashes: a collision must never turn a formatting change into a lost edit.
function equal(a: unknown, b: unknown): boolean {
  if (a === b) return true;
  if (!a || !b || typeof a !== "object" || typeof b !== "object") return false;
  if (Array.isArray(a) !== Array.isArray(b)) return false;
  if (Array.isArray(a) && a.length !== (b as unknown[]).length) return false;
  if (a instanceof Uint8Array) {
    return b instanceof Uint8Array && a.length === b.length && a.every((value, i) => value === b[i]);
  }
  const left = a as Record<string, unknown>, right = b as Record<string, unknown>;
  return Object.keys(left).every(key => equal(left[key], right[key]))
    && Object.keys(right).every(key => left[key] !== undefined || right[key] === undefined);
}

function cellChange(a: Cell, b: Cell, sheet: Sheet): Change | undefined {
  const { text, value, ...oldStyle } = a;
  const { text: next, value: result, ...newStyle } = b;
  if (!equal(oldStyle, newStyle)) return;
  if (isTextFormat(sheet.cellNumberFormat(b))) {
    if (text && next && text.length <= 32767 && text.length === next.length && value === undefined && result === undefined) return { value: next };
    return;
  }
  if (typeof value !== "number") return;
  const formula = !!text?.startsWith("=");
  if (formula ? text !== next : !next?.trim() || !Number.isFinite(Number(next))) return;
  const number = result ?? Number(next);
  if (typeof number !== "number" || !Number.isFinite(number)) return;
  if (!formula && number !== Number(next)) return;
  return { value: number, formula };
}

function changes(original: Sheet, edited: Sheet): Changes | undefined {
  const writer = new WorkbookWriter();
  if (original.xlsSourceIndex !== edited.xlsSourceIndex || !equal(original.xlsCharts, edited.xlsCharts)
    || !equal(original.xlsPrintRecords, edited.xlsPrintRecords)
    || !equal(writer.writeSheet(original, false), writer.writeSheet(edited, false))) return;
  const result: Changes = new Map();
  let valid = true, rows = 0;
  original.rows.each((ri, row) => {
    if (!valid) return;
    rows++;
    const current = edited.rows.get(ri);
    if (!current || current.height !== row.height || current.hidden !== row.hidden ||
      Object.keys(current.cells ?? {}).length !== Object.keys(row.cells ?? {}).length) {
      valid = false;
      return;
    }
    for (const [key, cell] of Object.entries(row.cells ?? {})) {
      const ci = Number(key);
      const next = current.cells?.[ci];
      if (equal(cell, next)) continue;
      const change = next && cellChange(cell, next, edited);
      if (!change || ci < 0 || ci >= 256) { valid = false; return; }
      result.set(ri * 256 + ci, change);
    }
  });
  edited.rows.each(() => rows--);
  return valid && rows === 0 ? result : undefined;
}

// An RK is either a signed 30-bit integer or the top 30 bits of a double,
// optionally divided by 100. Never round a value just to fit a record.
function encodeRk(value: number) {
  for (const factor of [1, 100]) {
    const n = Math.round(value * factor);
    if (n >= -0x20000000 && n < 0x20000000 && n / factor === value) return (n << 2) | (factor === 100 ? 3 : 2);
  }
  const bits = new DataView(new ArrayBuffer(8));
  bits.setFloat64(0, value, true);
  const high = bits.getInt32(4, true);
  if (!bits.getUint32(0, true) && !(high & 3)) return high;
}

function patchSheet(stream: BiffStream, offset: number, pending: Changes,
  recalculate: boolean, selected: boolean | undefined, labels?: Labels): boolean {
  let windowFound = false;
  let depth = 0;
  for (const { id, view } of stream.records(offset)) {
    if (id === BOF) depth++;
    if (id === EOF) {
      depth--;
      if (!depth) return !pending.size && (selected === undefined || windowFound);
    }
    if (depth !== 1) continue;
    if (id === 0x23e && selected !== undefined) {
      // Window2 is per worksheet. Leave panes, gridlines, zoom and other view bits intact.
      if (windowFound) return false;
      windowFound = true;
      const flags = view.getUint16(0, true);
      view.setUint16(0, selected ? flags | 0x600 : flags & ~0x600, true);
    }
    if (!recalculate) continue;
    if (id === 0xfd && labels) {
      const index = view.getUint32(6, true);
      if (index >= labels.uses.length) return false;
      labels.total++;
      // Count all LabelSst references, including cells on other sheets.
      if (labels.uses[index] < 2) labels.uses[index]++;
      const key = view.getUint16(0, true) * 256 + view.getUint16(2, true);
      const change = pending.get(key);
      if (change) {
        if (typeof change.value !== "string") return false;
        labels.edits.set(index, change.value);
        pending.delete(key);
      }
      continue;
    }
    if (id === 6) {
      // Ask Excel to refresh formulas, including ones the web engine cannot evaluate.
      view.setUint16(14, view.getUint16(14, true) | 2, true);
    } else if (id !== 0x203 && id !== 0x27e && id !== 0xbd) continue;
    const ri = view.getUint16(0, true), first = view.getUint16(2, true);
    const last = id === 0xbd ? view.getUint16(view.byteLength - 2, true) : first;
    for (let ci = first; ci <= last; ci++) {
      const key = ri * 256 + ci, change = pending.get(key);
      if (!change) continue;
      if (!("formula" in change) || change.formula !== (id === 6)) return false;
      if (id === 0x203 || id === 6) view.setFloat64(6, change.value, true);
      else {
        const encoded = encodeRk(change.value);
        if (encoded === undefined) return false;
        view.setInt32(6 + (ci - first) * 6, encoded, true);
      }
      pending.delete(key);
    }
  }
  return false;
}

// Only patch existing, fixed-width values. Keep the original OLE directory,
// other streams, BIFF offsets, name indices, object links and formula tokens.
export function patchXlsValues(book: Workbook) {
  const source = book.xlsSource;
  if (!source) return;
  const file = new CompoundFile(source);
  const name = file.has("Workbook") ? "Workbook" : "Book";
  const bytes = file.read(name);
  if (!bytes) return;
  const stream = new BiffStream(bytes);
  const original = readWorkbookStream(stream);
  if (original.sheets.length !== book.sheets.length
    || !equal(original.protection, book.protection) || !equal(original.fileSharing, book.fileSharing)
    || !equal(original.definedNames, book.definedNames) || book.keepEditables || book.editControlConfigured || book.enforceEditLock) return;
  const pending: Changes[] = [];
  for (const [i, sheet] of book.sheets.entries()) {
    const list = changes(original.sheets[i], sheet);
    if (!list) return;
    pending.push(list);
  }
  const recalculate = pending.some(list => list.size);
  const switchTab = book.activeIndex !== original.activeIndex;
  if (!recalculate && !switchTab) return { bytes: source.slice(0), recalculate };
  const editLabels = pending.some(list => {
    for (const change of list.values()) if (typeof change.value === "string") return true;
    return false;
  });
  const active = book.sheets[book.activeIndex];
  if (!active) return;
  let windowFound = false;
  const offsets: number[] = [];
  let sst: BiffRecord[] | undefined;
  for (const record of stream.records(0)) {
    const { id, view } = record;
    if (editLabels && id === 0xfc) {
      if (sst) return;
      sst = stream.continued(record);
    }
    if (id === EOF) break;
    // The model normalizes 1904 dates. Rebuild in that case.
    if (recalculate && id === 0x22 && view.getUint16(0, true)) return;
    if (switchTab && id === 0x3d) {
      // Window1 uses the original BoundSheet index, including non-worksheet tabs.
      // Multiple windows and grouped selections need more than a single tab update.
      if (windowFound || view.byteLength < 18 || view.getUint16(14, true) !== 1 ||
        view.getUint16(10, true) !== original.active().xlsSourceIndex ||
        active.xlsSourceIndex === undefined || active.visibility !== "visible") return;
      windowFound = true;
      view.setUint16(10, active.xlsSourceIndex, true);
      if (view.getUint16(12, true) > active.xlsSourceIndex) view.setUint16(12, active.xlsSourceIndex, true);
    }
    if (id !== 0x85) continue;
    if (view.getUint8(5) === 0) offsets.push(view.getUint32(0, true));
    else if (editLabels) return; // Cannot verify shared string usage on skipped sheets.
  }
  if (offsets.length !== pending.length || (switchTab && !windowFound) || (editLabels && !sst)) return;
  const labels: Labels | undefined = sst && {
    uses: new Uint8Array(sst[0].view.getUint32(4, true)), total: 0, edits: new Map(),
  };
  for (const [index, offset] of offsets.entries()) {
    const selected = switchTab ? index === book.activeIndex : undefined;
    if (!patchSheet(stream, offset, pending[index], recalculate, selected, labels)) return;
  }
  if (labels && sst) {
    if (labels.total !== sst[0].view.getUint32(0, true)) return;
    for (const index of labels.edits.keys()) if (labels.uses[index] !== 1) return;
    if (!patchSharedStrings(sst, labels.edits)) return;
  }
  const result = file.replaceStream(name, bytes);
  if (result) return { bytes: result, recalculate };
}
