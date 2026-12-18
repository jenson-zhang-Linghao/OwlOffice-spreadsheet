import { shiftPageLayout, type PageLayout } from "../model/PageLayout";
import type { Sheet } from "../model/Sheet";
import { shiftChartSources, type SheetChart } from "../model/SheetChart";
import type { ConditionalRule, StyledTable } from "../model/HomeStyles";
import { shiftSheetFormulas } from "../formula/shiftRefs";
import type { AutoFilterJson } from "../model/AutoFilter";
import type { CellRange } from "../model/CellRange";
import type { ColData } from "../model/Cols";
import type { RowData } from "../model/Rows";
import type { EditCommand } from "./EditCommand";
import type { EditHost } from "./EditHost";

export class DeleteColumnCommand implements EditCommand {
  private readonly sheet: Sheet;
  private restoreReferences!: () => void;
  private rowSnap!: Map<number, RowData>;
  private colSnap!: Map<number, ColData>;
  private mergeSnap!: CellRange[];
  private filterSnap!: AutoFilterJson;
  private ruleSnap: ConditionalRule[] = [];
  private tableSnap: StyledTable[] = [];
  private chartSnap = new Map<Sheet, SheetChart[]>();
  private pageLayoutSnap!: PageLayout;
  private freezeSnap: [number, number] = [0, 0];
  private rowLen = 0;
  private colLen = 0;

  constructor(
    private readonly host: EditHost,
    private readonly index: number,
    private readonly count: number,
  ) {
    this.sheet = host.sheet();
  }

  do(): void {
    const sheet = this.sheet;
    this.rowSnap = sheet.rows.snapshot();
    this.colSnap = sheet.cols.snapshot();
    this.mergeSnap = sheet.merges.snapshot();
    this.filterSnap = sheet.captureFilter();
    this.ruleSnap = sheet.conditionalRules;
    this.tableSnap = sheet.styledTables;
    this.pageLayoutSnap = sheet.pageLayout;
    this.freezeSnap = [sheet.freeze[0], sheet.freeze[1]];
    this.rowLen = sheet.rows.len;
    this.colLen = sheet.cols.len;
    sheet.cols.remove(this.index, this.count);
    sheet.rows.shiftCells("column", this.index, -this.count);
    sheet.merges.shift("column", this.index, -this.count);
    sheet.autoFilter.shift("column", this.index, -this.count);
    sheet.shiftHomeStyles("column", this.index, -this.count);
    this.chartSnap = shiftChartSources(this.host.workbook?.sheets ?? [sheet], sheet, "column", this.index, -this.count);
    sheet.pageLayout = shiftPageLayout(sheet.pageLayout, "column", this.index, -this.count);
    sheet.shiftFreeze("column", this.index, -this.count);
    sheet.refreshFilterView();
    this.restoreReferences = shiftSheetFormulas(sheet, { type: "column", index: this.index, count: -this.count }, this.host.workbook);
    this.host.engine().recalculate(sheet);
    this.host.afterChange();
  }

  undo(): void {
    const sheet = this.sheet;
    sheet.rows.restore(this.rowSnap, this.rowLen);
    sheet.cols.restore(this.colSnap, this.colLen);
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
