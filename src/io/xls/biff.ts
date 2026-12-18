import { binaryView } from "./CompoundFile";

export const BIFF8 = 0x0600;
export const BOF = 0x0809;
export const EOF = 0x000a;
export const CONTINUE = 0x003c;
export const MAX_XLS_ROWS = 65536;
export const MAX_XLS_COLS = 256;

export interface BiffRecord {
  id: number;
  bytes: Uint8Array;
  view: DataView;
  offset: number;
  end: number;
}

/** BIFF worksheet and globals offsets are relative to the Workbook stream. */
export class BiffStream {
  private readonly view: DataView;

  constructor(private readonly bytes: Uint8Array) {
    this.view = binaryView(bytes);
  }

  slice(start: number, end: number): Uint8Array {
    return this.bytes.slice(start, end);
  }

  record(offset: number): BiffRecord {
    if (offset < 0 || offset + 4 > this.bytes.length) throw new RangeError("BIFF record header");
    const id = this.view.getUint16(offset, true);
    const end = offset + 4 + this.view.getUint16(offset + 2, true);
    if (end > this.bytes.length) throw new RangeError("BIFF record length");
    const bytes = this.bytes.subarray(offset + 4, end);
    return { id, bytes, view: binaryView(bytes), offset, end };
  }

  *records(offset: number): Generator<BiffRecord> {
    while (offset < this.bytes.length) {
      const record = this.record(offset);
      yield record;
      offset = record.end;
    }
  }

  continued(record: BiffRecord): BiffRecord[] {
    const result = [record];
    let offset = record.end;
    while (offset + 4 <= this.bytes.byteLength && this.view.getUint16(offset, true) === CONTINUE) {
      const next = this.record(offset);
      result.push(next);
      offset = next.end;
    }
    return result;
  }
}

/** BIFF8 compressed Unicode stores each code unit's low byte, not a legacy codepage. */
export function biffCharacters(bytes: Uint8Array, offset: number, count: number, wide: boolean): string {
  const end = offset + count * (wide ? 2 : 1);
  if (offset < 0 || end > bytes.length) throw new RangeError("BIFF string");
  const parts: string[] = [];
  const view = binaryView(bytes);
  for (let at = offset; at < end;) {
    const characters: number[] = [];
    for (let n = 0; n < 4096 && at < end; n++) {
      characters.push(wide ? view.getUint16(at, true) : bytes[at]);
      at += wide ? 2 : 1;
    }
    parts.push(String.fromCharCode(...characters));
  }
  return parts.join("");
}

export function biffString(bytes: Uint8Array, offset: number, count: number): { text: string; end: number } {
  if (offset >= bytes.length) throw new RangeError("BIFF string options");
  const wide = (bytes[offset] & 1) !== 0;
  const start = offset + 1;
  return { text: biffCharacters(bytes, start, count, wide), end: start + count * (wide ? 2 : 1) };
}

export const BIFF_ERRORS: Record<number, string> = {
  0x00: "#NULL!", 0x07: "#DIV/0!", 0x0f: "#VALUE!", 0x17: "#REF!",
  0x1d: "#NAME?", 0x24: "#NUM!", 0x2a: "#N/A", 0x2b: "#GETTING_DATA",
};
