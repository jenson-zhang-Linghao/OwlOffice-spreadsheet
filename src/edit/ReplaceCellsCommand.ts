import { cloneCell, type Cell } from "../model/Cell";
import { CellRange } from "../model/CellRange";
import { parseTypedInput, writeParsedInput } from "../model/InputParse";
import type { IncomingCell } from "./dataValidation";
import type { Sheet } from "../model/Sheet";
import type { EditCommand } from "./EditCommand";
import type { EditHost } from "./EditHost";

export type CellReplacement = { ri: number; ci: number; cell: Cell | undefined };

export class ReplaceCellsCommand implements EditCommand {
  private readonly sheet: Sheet;
  private before: CellReplacement[] = [];
  private heights = new Map<number, number | undefined>();
  private rowLength = 0;
  private columnLength = 0;

  constructor(private readonly host: EditHost, private readonly changes: CellReplacement[] | IncomingCell[]) {
    this.sheet = host.sheet();
  }

  do(): void {
    const sheet = this.sheet;
    this.before = this.changes.map(({ ri, ci }) => ({ ri, ci, cell: cloneCell(sheet.rows.getCell(ri, ci)) }));
    this.rowLength = sheet.rows.len;
    this.columnLength = sheet.cols.len;
    this.heights.clear();
    for (const change of this.changes) {
      const { ri, ci } = change;
      if (!this.heights.has(ri)) this.heights.set(ri, sheet.rows.get(ri)?.height);
      sheet.rows.len = Math.max(sheet.rows.len, ri + 1);
      sheet.cols.len = Math.max(sheet.cols.len, ci + 1);
      if ("cell" in change) sheet.rows.setCell(ri, ci, cloneCell(change.cell));
      else writeParsedInput(sheet, ri, ci, parseTypedInput(change.text, sheet.getCellStyle(ri, ci).numFmt));
    }
    this.refresh(true);
  }

  undo(): void {
    const sheet = this.sheet;
    for (const { ri, ci, cell } of this.before) sheet.rows.setCell(ri, ci, cloneCell(cell));
    for (const [ri, height] of this.heights) {
      const row = sheet.rows.get(ri);
      if (row) row.height = height;
    }
    sheet.rows.len = this.rowLength;
    sheet.cols.len = this.columnLength;
    this.refresh();
  }

  private refresh(grow = false): void {
    this.host.engine().recalculateAt(this.changes.map(({ ri, ci }) => ({ sheet: this.sheet, ri, ci })));
    if (grow) {
      for (const { ri, ci } of this.changes) this.sheet.growRowsToFit(CellRange.cell(ri, ci));
    }
    this.sheet.refreshFilterView();
    this.host.afterChange();
  }
}
