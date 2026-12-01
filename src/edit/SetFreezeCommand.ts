import type { EditCommand } from "./EditCommand";
import type { EditHost } from "./EditHost";
import type { Sheet } from "../model/Sheet";

export class SetFreezeCommand implements EditCommand {
  private prev: [number, number] = [0, 0];
  private readonly sheet: Sheet;

  constructor(
    private readonly host: EditHost,
    private readonly fri: number,
    private readonly fci: number,
  ) {
    this.sheet = host.sheet();
  }

  do(): void {
    const sheet = this.sheet;
    this.prev = [sheet.freeze[0], sheet.freeze[1]];
    sheet.setFreeze(this.fri, this.fci);
    this.host.afterChange();
  }

  undo(): void {
    this.sheet.setFreeze(this.prev[0], this.prev[1]);
    this.host.afterChange();
  }
}
