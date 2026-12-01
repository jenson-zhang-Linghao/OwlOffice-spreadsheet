import type { Sheet } from "../model/Sheet";
import type { SheetChart } from "../model/SheetChart";
import type { EditCommand } from "./EditCommand";

export class ChangeChartCommand implements EditCommand {
  private readonly before: SheetChart[];
  private readonly after: SheetChart[];

  constructor(
    private readonly sheet: Sheet,
    id: number,
    chart: SheetChart | undefined,
    private readonly onChange: () => void,
  ) {
    this.before = sheet.charts;
    const index = this.before.findIndex((item) => item.id === id);
    this.after = [...this.before];
    if (index < 0) {
      if (chart) this.after.push(chart);
    } else {
      this.after.splice(index, 1, ...(chart ? [chart] : []));
    }
  }

  do(): void {
    this.sheet.charts = this.after;
    this.onChange();
  }

  undo(): void {
    this.sheet.charts = this.before;
    this.onChange();
  }
}
