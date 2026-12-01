import type { Cell } from "../model/Cell";
import { CellRange } from "../model/CellRange";
import type { Sheet } from "../model/Sheet";
import type { EditCommand } from "./EditCommand";
import type { EditHost } from "./EditHost";

export class MergeCommand implements EditCommand {
  private before = new Map<string, Cell | undefined>();
  private mergeSnap: CellRange[] = [];
  private readonly sheet: Sheet;

  constructor(
    private readonly host: EditHost,
    range: CellRange,
    private readonly mode: "normal" | "center" | "across" = "normal",
  ) {
    this.range = range.clone();
    this.sheet = host.sheet();
  }

  private readonly range: CellRange;

  do(): void {
    const sheet = this.sheet;
    this.mergeSnap = sheet.merges.snapshot();
    this.before = sheet.snapshotCells(this.range);
    if (this.mode === "across") {
      for (let ri = this.range.sri; ri <= this.range.eri; ri += 1) {
        sheet.merge(new CellRange(ri, this.range.sci, ri, this.range.eci));
      }
    } else {
      sheet.merge(this.range);
      if (this.mode === "center") {
        sheet.applyStylePatch(CellRange.cell(this.range.sri, this.range.sci), { align: "center" });
      }
    }
    this.host.afterChange();
  }

  undo(): void {
    const sheet = this.sheet;
    sheet.merges.restore(this.mergeSnap);
    sheet.restoreCells(this.before);
    this.host.afterChange();
  }
}
