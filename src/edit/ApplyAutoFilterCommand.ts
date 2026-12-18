import type { AutoFilterJson } from "../model/AutoFilter";
import type { EditCommand } from "./EditCommand";
import type { EditHost } from "./EditHost";
import { ReplaceCellsCommand } from "./ReplaceCellsCommand";
import { sortedCellChanges } from "./sortCells";

export class ApplyAutoFilterCommand implements EditCommand {
  private readonly sheet;
  private sort?: ReplaceCellsCommand;
  private before: AutoFilterJson = {};

  constructor(
    private readonly host: EditHost,
    private readonly ci: number,
    private readonly order: "asc" | "desc" | undefined | null,
    private readonly values: string[] | undefined,
  ) { this.sheet = host.sheet(); }

  do(): void {
    const sheet = this.sheet;
    this.before = sheet.captureFilter();
    if (this.values?.length) sheet.autoFilter.addFilter(this.ci, "in", this.values);
    else if (this.values) sheet.autoFilter.filters = sheet.autoFilter.filters.filter(item => item.ci !== this.ci);
    // A filter-only edit leaves the existing sort (possibly on another column) intact.
    if (this.order !== null) sheet.autoFilter.setSort(this.ci, this.order, true);
    if (this.order) {
      const range = sheet.autoFilter.range();
      range.sri += 1;
      this.sort ??= new ReplaceCellsCommand(this.host, sortedCellChanges(sheet, range, this.ci, this.order));
      this.sort.do();
      return;
    }
    sheet.refreshFilterView();
    this.host.afterChange();
  }

  undo(): void {
    this.sheet.restoreFilter(this.before);
    if (this.sort) return this.sort.undo();
    this.host.afterChange();
  }
}
