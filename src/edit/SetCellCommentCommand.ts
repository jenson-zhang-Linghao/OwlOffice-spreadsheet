import { cloneCell } from "../model/Cell";
import type { CellComment } from "../model/CellComment";
import type { Sheet } from "../model/Sheet";
import type { EditCommand } from "./EditCommand";
import type { EditHost } from "./EditHost";

export class SetCellCommentCommand implements EditCommand {
  private readonly sheet: Sheet;
  private previous?: CellComment;

  constructor(private readonly host: EditHost, private readonly ri: number, private readonly ci: number,
    private readonly thread?: CellComment) {
    this.sheet = host.sheet();
  }

  do(): void {
    this.previous = this.sheet.getCell(this.ri, this.ci)?.comment;
    this.write(this.thread);
  }

  undo(): void {
    this.write(this.previous);
  }

  private write(thread?: CellComment): void {
    const cell = cloneCell(this.sheet.getCell(this.ri, this.ci)) ?? {};
    if (thread) cell.comment = thread;
    else delete cell.comment;
    this.sheet.rows.setCell(this.ri, this.ci, cell);
    this.host.afterChange();
  }
}
