import { biffCharacters, type BiffRecord } from "./biff";

export function readSharedStrings(records: BiffRecord[]): string[] {
  const count = records[0].view.getUint32(4, true);
  if (count > Math.floor((records.reduce((size, record) => size + record.bytes.length, 0) - 8) / 3)) {
    throw new RangeError("BIFF shared string count");
  }
  const cursor = new StringBlocks(records, 8);
  const strings: string[] = [];
  for (let i = 0; i < count; i++) strings.push(cursor.richString());
  return strings;
}

export function readContinuedString(records: BiffRecord[], offset = 0): string {
  const cursor = new StringBlocks(records, offset);
  const length = cursor.uint(2);
  const flags = cursor.uint(1);
  return cursor.characters(length, (flags & 1) !== 0);
}

class StringBlocks {
  private index = 0;

  constructor(private readonly records: BiffRecord[], private offset: number) {}

  richString(): string {
    const count = this.uint(2);
    const flags = this.uint(1);
    const runs = flags & 8 ? this.uint(2) : 0;
    const extension = flags & 4 ? this.uint(4) : 0;
    const text = this.characters(count, (flags & 1) !== 0);
    this.skip(runs * 4 + extension);
    return text;
  }

  uint(length: number): number {
    let value = 0;
    for (let i = 0; i < length; i++) {
      if (this.offset === this.current().length) this.next();
      value += this.current()[this.offset++] * 256 ** i;
    }
    return value;
  }

  characters(count: number, wide: boolean): string {
    const parts: string[] = [];
    while (count > 0) {
      if (this.offset === this.current().length) {
        this.next();
        if (this.current().length < 2) throw new RangeError("BIFF continued string");
        wide = (this.current()[this.offset++] & 1) !== 0;
      }
      const width = wide ? 2 : 1;
      const available = Math.floor((this.current().length - this.offset) / width);
      if (!available) throw new RangeError("BIFF split Unicode character");
      const chunk = Math.min(count, available);
      parts.push(biffCharacters(this.current(), this.offset, chunk, wide));
      this.offset += chunk * width;
      count -= chunk;
    }
    return parts.join("");
  }

  private skip(count: number): void {
    while (count > 0) {
      if (this.offset === this.current().length) this.next();
      const take = Math.min(count, this.current().length - this.offset);
      this.offset += take;
      count -= take;
    }
  }

  private next(): void {
    if (++this.index >= this.records.length || !this.current().length) throw new RangeError("BIFF string continuation");
    this.offset = 0;
  }

  private current(): Uint8Array {
    return this.records[this.index].bytes;
  }
}
