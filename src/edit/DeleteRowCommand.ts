import { shiftPageLayout, type PageLayout } from "../model/PageLayout";
import type { Sheet } from "../model/Sheet";
import { shiftChartSources, type SheetChart } from "../model/SheetChart";
import type { ConditionalRule, StyledTable } from "../model/HomeStyles";
import { shiftSheetFormulas } from "../formula/shiftRefs";
import type { AutoFilterJson } from "../model/AutoFilter";
import type { CellRange } from "../model/CellRange";
import type { RowData } from "../model/Rows";
import type { EditCommand } from "./EditCommand";
import type { EditHost } from "./EditHost";

export class DeleteRowCommand implements EditCommand {
  private readonly sheet: Sheet;
  private restoreReferences!: () => void;
  private snapshot!: Map<number, RowData>;
  private mergeSnap!: CellRange[];
  private filterSnap!: AutoFilterJson;
  private ruleSnap: ConditionalRule[] = [];
  private tableSnap: StyledTable[] = [];
  private chartSnap = new Map<Sheet, SheetChart[]>();
  private pageLayoutSnap!: PageLayout;
  private freezeSnap: [number, number] = [0, 0];
  private len = 0;

  constructor(
    private readonly host: EditHost,
    private readonly index: number,
    private readonly count: number,
  ) {
    this.sheet = host.sheet();
  }

  do(): void {
    const sheet = this.sheet;
    this.snapshot = sheet.rows.snapshot();
    this.mergeSnap = sheet.merges.snapshot();
    this.filterSnap = sheet.captureFilter();
    this.ruleSnap = sheet.conditionalRules;
    this.tableSnap = sheet.styledTables;
    this.pageLayoutSnap = sheet.pageLayout;
    this.freezeSnap = [sheet.freeze[0], sheet.freeze[1]];
    this.len = sheet.rows.len;
    sheet.rows.remove(this.index, this.count);
    sheet.merges.shift("row", this.index, -this.count);
    sheet.autoFilter.shift("row", this.index, -this.count);
    sheet.shiftHomeStyles("row", this.index, -this.count);
    this.chartSnap = shiftChartSources(this.host.workbook?.sheets ?? [sheet], sheet, "row", this.index, -this.count);
    sheet.pageLayout = shiftPageLayout(sheet.pageLayout, "row", this.index, -this.count);
    sheet.shiftFreeze("row", this.index, -this.count);
    sheet.refreshFilterView();
    this.restoreReferences = shiftSheetFormulas(sheet, { type: "row", index: this.index, count: -this.count }, this.host.workbook);
    this.host.engine().recalculate(sheet);
    this.host.afterChange();
  }

  undo(): void {
    const sheet = this.sheet;
    sheet.rows.restore(this.snapshot, this.len);
    sheet.merges.restore(this.mergeSnap);
    sheet.restoreFilter(this.filterSnap);
    sheet.conditionalRules = this.ruleSnap;
    sheet.styledTables = this.tableSnap;
    for (const [owner, charts] of this.chartSnap) owner.charts = charts;
    sheet.pageLayout = this.pageLayoutSnap;
    this.restoreReferences();
    sheet.setFreeze(this.freezeSnap[0], this.freezeSnap[1]);
    this.host.engine().recalculate(sheet);
    this.host.afterChange();
  }
}
