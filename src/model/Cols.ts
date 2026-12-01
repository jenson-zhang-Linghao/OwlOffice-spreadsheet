import { DEFAULT_COL_LEN, DEFAULT_COL_WIDTH } from "../shared/constants";

export interface ColData {
  width?: number;
  hidden?: boolean;
}

export class Cols {
  len: number;
  width: number;
  private data = new Map<number, ColData>();

  constructor(len = DEFAULT_COL_LEN, width = DEFAULT_COL_WIDTH) {
    this.len = len;
    this.width = width;
  }

  getWidth(ci: number): number {
    return this.data.get(ci)?.width ?? this.width;
  }

  getCustomWidth(ci: number): number | undefined {
    return this.data.get(ci)?.width;
  }

  setWidth(ci: number, width: number | undefined): void {
    this.update(ci, { width });
  }

  isHidden(ci: number): boolean {
    return this.data.get(ci)?.hidden === true;
  }

  visibleWidth(ci: number): number {
    return this.isHidden(ci) ? 0 : this.getWidth(ci);
  }

  *hiddenIndexes(): Generator<number> {
    for (const [index, item] of this.data) {
      if (item.hidden) yield index;
    }
  }

  setHidden(ci: number, hidden: boolean): void {
    this.update(ci, { hidden: hidden || undefined });
  }

  private update(ci: number, patch: ColData): void {
    const before = this.data.get(ci);
    const col = { ...before, ...patch };
    if (col.width !== undefined || col.hidden) this.data.set(ci, col);
    else this.data.delete(ci);
  }

  insert(index: number, n: number): void {
    const next = new Map<number, ColData>();
    for (const [ci, col] of this.data) {
      next.set(ci >= index ? ci + n : ci, col);
    }
    this.data = next;
    this.len += n;
  }

  remove(index: number, n: number): Map<number, ColData> {
    const removed = new Map<number, ColData>();
    const next = new Map<number, ColData>();
    for (const [ci, col] of this.data) {
      if (ci >= index && ci < index + n) {
        removed.set(ci, col);
      } else if (ci >= index + n) {
        next.set(ci - n, col);
      } else {
        next.set(ci, col);
      }
    }
    this.data = next;
    this.len = Math.max(1, this.len - n);
    return removed;
  }

  snapshot(): Map<number, ColData> {
    return new Map(this.data);
  }

  restore(snapshot: Map<number, ColData>, len: number): void {
    this.data = new Map(snapshot);
    this.len = len;
  }

  getData(): Record<string, unknown> {
    const out: Record<string, unknown> = { len: this.len };
    for (const [ci, col] of this.data) {
      if (col.width !== undefined || col.hidden) {
        out[String(ci)] = { ...col };
      }
    }
    return out;
  }

  setData(raw: Record<string, unknown> | undefined): void {
    this.data.clear();
    if (!raw) {
      return;
    }
    if (typeof raw.len === "number") {
      this.len = raw.len;
    }
    for (const [key, value] of Object.entries(raw)) {
      if (key === "len" || !value || typeof value !== "object") {
        continue;
      }
      const ci = Number(key);
      if (!Number.isInteger(ci)) {
        continue;
      }
      const { width, hidden } = value as ColData;
      if (width !== undefined || hidden === true) this.data.set(ci, { width, hidden: hidden === true || undefined });
    }
  }
}
