import type { Cell } from "../model/Cell";
import type { CellRange } from "../model/CellRange";
import type { Sheet } from "../model/Sheet";
import type { EditCommand } from "./EditCommand";
import type { EditHost } from "./EditHost";

export class UnmergeCommand implements EditCommand {
  private before = new Map<string, Cell | undefined>();
  private mergeSnap: CellRange[] = [];
  private readonly sheet: Sheet;

  constructor(
    private readonly host: EditHost,
    private readonly range: CellRange,
  ) {
    this.sheet = host.sheet();
  }

  do(): void {
    const sheet = this.sheet;
    this.mergeSnap = sheet.merges.snapshot();
    this.before = new Map();
    for (const merge of this.mergeSnap.filter((candidate) => candidate.intersects(this.range))) {
      for (const [key, cell] of sheet.snapshotCells(merge)) this.before.set(key, cell);
      sheet.unmerge(merge);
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
