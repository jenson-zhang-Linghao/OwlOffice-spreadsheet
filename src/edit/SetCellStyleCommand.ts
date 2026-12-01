import type { Sheet } from "../model/Sheet";
import type { Cell } from "../model/Cell";
import type { CellRange } from "../model/CellRange";
import type { CellStyle } from "../model/CellStyle";
import type { EditCommand } from "./EditCommand";
import type { EditHost } from "./EditHost";
import { asRanges, snapshotRanges } from "./rangeList";

export class SetCellStyleCommand implements EditCommand {
  private readonly sheet: Sheet;
  private heights = new Map<number, number | undefined>();
  private before = new Map<string, Cell | undefined>();
  private readonly ranges: CellRange[];

  constructor(
    private readonly host: EditHost,
    range: CellRange | CellRange[],
    private readonly patch: CellStyle | "clear",
  ) {
    this.ranges = asRanges(range);
    this.sheet = host.sheet();
  }

  do(): void {
    const sheet = this.sheet;
    this.before = snapshotRanges(sheet, this.ranges);
    this.heights.clear();
    if (this.patch !== "clear" && (this.patch.textwrap || this.patch.rotation)) {
      for (const range of this.ranges) {
        for (let ri = range.sri; ri <= range.eri; ri += 1) this.heights.set(ri, sheet.rows.get(ri)?.height);
      }
    }
    for (const range of this.ranges) {
      if (this.patch === "clear") {
        sheet.clearStyle(range);
      } else {
        sheet.applyStylePatch(range, this.patch);
      }
    }
    this.host.afterChange();
  }

  undo(): void {
    this.sheet.restoreCells(this.before);
    for (const [ri, height] of this.heights) {
      const row = this.sheet.rows.get(ri);
      if (row) row.height = height;
    }
    this.host.afterChange();
  }
}
