import type { Cell } from "./Cell";
import { CellRange } from "./CellRange";

export interface SpillEntry {
  ri: number;
  ci: number;
  cells: Cell[][];
}

/** Array results are derived from their anchor, so edits and undo only store real cells. */
export class FormulaSpills {
  private readonly anchors = new Map<number, SpillEntry>();
  private readonly children = new Map<number, { value: Cell; anchor: SpillEntry }>();

  get active(): boolean { return this.anchors.size > 0; }

  clear(): void {
    this.anchors.clear();
    this.children.clear();
  }

  get(ri: number, ci: number): Cell | undefined {
    return this.children.size ? this.children.get(key(ri, ci))?.value : undefined;
  }

  childAnchor(ri: number, ci: number): SpillEntry | undefined {
    return this.children.size ? this.children.get(key(ri, ci))?.anchor : undefined;
  }

  atAnchor(ri: number, ci: number): SpillEntry | undefined {
    return this.anchors.get(key(ri, ci));
  }

  set(entry: SpillEntry): void {
    const { ri, ci, cells } = entry;
    this.anchors.set(key(ri, ci), entry);
    cells.forEach((row, r) => row.forEach((cell, c) => {
      if (r || c) this.children.set(key(ri + r, ci + c), { value: cell, anchor: entry });
    }));
  }

  entries(): SpillEntry[] {
    return [...this.anchors.values()];
  }

  blocks(range: CellRange): boolean {
    for (const entry of this.anchors.values()) {
      if (!entry.cells.length) continue;
      const span = spillRange(entry);
      if (span.intersects(range) && !range.includes(entry.ri, entry.ci)) return true;
      if (span.intersects(range) && range.multiple() && !range.contains(span)) return true;
    }
    return false;
  }
}

export function spillRange({ ri, ci, cells }: SpillEntry): CellRange {
  return new CellRange(ri, ci, ri + Math.max(0, cells.length - 1), ci + Math.max(0, (cells[0]?.length ?? 0) - 1));
}

function key(ri: number, ci: number): number {
  return ri * 16384 + ci;
}
