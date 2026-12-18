import { t } from "../../i18n/locale";
import { BIFF8, BOF, CONTINUE, MAX_XLS_COLS, MAX_XLS_ROWS } from "./biff";
import type { CellRange } from "../../model/CellRange";

const MAX_PAYLOAD = 8224;

export function checkPosition(row: number, column: number) {
  if (row < 0 || column < 0 || row >= MAX_XLS_ROWS || column >= MAX_XLS_COLS) {
    throw new Error(t("XLS 最多支持 65,536 行和 256 列。请先移除超出范围的内容。"));
  }
}

export class BiffWriter {
  private view = new DataView(new ArrayBuffer(256));
  length = 0;

  private reserve(n: number) {
    const at = this.length;
    this.length += n;
    if (this.length > this.view.byteLength) {
      const buffer = new ArrayBuffer(Math.max(this.view.byteLength * 2, this.length));
      new Uint8Array(buffer).set(new Uint8Array(this.view.buffer));
      this.view = new DataView(buffer);
    }
    return at;
  }

  data() { return new Uint8Array(this.view.buffer, 0, this.length); }
  byte(n: number) { const at = this.reserve(1); this.view.setUint8(at, n); return this; }
  word(n: number) { const at = this.reserve(2); this.view.setUint16(at, n, true); return this; }
  dword(n: number) { const at = this.reserve(4); this.patch(at, n); return this; }
  patch(at: number, n: number) { this.view.setUint32(at, n, true); }
  double(n: number) { const at = this.reserve(8); this.view.setFloat64(at, n, true); return this; }
  bytes(bytes: Uint8Array | number[]) {
    const at = this.reserve(bytes.length);
    this.data().set(bytes, at);
    return this;
  }
  wide(value: string) {
    const at = this.reserve(value.length * 2);
    for (let i = 0; i < value.length; i++) this.view.setUint16(at + 2 * i, value.charCodeAt(i), true);
    return this;
  }
  string(value: string, short = false) {
    if (value.length > (short ? 255 : 32767)) throw new Error(t("文本超过 XLS 允许的长度，无法保存。"));
    if (short) this.byte(value.length);
    else this.word(value.length);
    return this.byte(1).wide(value);
  }
  range(range: CellRange) {
    checkPosition(range.eri, range.eci);
    return this.word(range.sri).word(range.eri).word(range.sci).word(range.eci);
  }
  record(id: number, write?: (out: BiffWriter) => void) {
    const start = this.length;
    this.word(id).word(0);
    write?.(this);
    const size = this.length - start - 4;
    if (size > MAX_PAYLOAD) throw new Error(t("记录超过 XLS 允许的长度，无法保存。"));
    this.view.setUint16(start + 2, size, true);
  }
  bof(type: number) {
    this.record(BOF, w => w.word(BIFF8).word(type).word(0x0dbb).word(0x07cc).dword(0x41).dword(6));
  }

  // A Continue record needs an encoding byte only if it resumes character data.
  strings(values: Iterable<string>, counts?: [number, number]) {
    let block = new BiffWriter();
    if (counts) block.dword(counts[0]).dword(counts[1]);
    let id = counts ? 0x00fc : 0x0207;
    const flush = () => {
      this.record(id, w => w.bytes(block.data()));
      id = CONTINUE;
      block = new BiffWriter();
    };
    for (const text of values) {
      if (text.length > 32767) throw new Error(t("文本超过 XLS 允许的长度，无法保存。"));
      if (MAX_PAYLOAD - block.length < 7) flush();
      block.word(text.length).byte(1);
      for (let i = 0; i < text.length;) {
        let end = Math.min(text.length, i + Math.floor((MAX_PAYLOAD - block.length) / 2));
        if (end < text.length && /[\ud800-\udbff]/.test(text[end - 1])) end--;
        block.wide(text.slice(i, end));
        i = end;
        if (i < text.length) {
          flush();
          block.byte(1);
        }
      }
    }
    flush();
  }
}
