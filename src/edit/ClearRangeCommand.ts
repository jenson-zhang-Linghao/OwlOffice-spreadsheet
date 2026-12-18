import { cloneCell, type Cell } from "../model/Cell";
import type { CellRange } from "../model/CellRange";
import type { RecalcOrigin } from "../formula/FormulaEngine";
import { clearRulesInRanges, type ConditionalRule } from "../model/HomeStyles";
import type { Sheet } from "../model/Sheet";
import type { EditCommand } from "./EditCommand";
import type { EditHost } from "./EditHost";
import { asRanges, snapshotRanges } from "./rangeList";

export function originsFromRange(sheet: Sheet, range: CellRange): RecalcOrigin[] {
  return originsFromRanges(sheet, [range]);
}

export function originsFromRanges(sheet: Sheet, ranges: CellRange[]): RecalcOrigin[] {
  const origins: RecalcOrigin[] = [];
  const seen = new Set<string>();
  for (const range of ranges) {
    range.each((ri, ci) => {
      const key = `${ri},${ci}`;
      if (seen.has(key)) {
        return;
      }
      seen.add(key);
      origins.push({ sheet, ri, ci });
    });
  }
  return origins;
}

export class ClearRangeCommand implements EditCommand {
  private rulesBefore: ConditionalRule[] = [];
  private before = new Map<string, Cell | undefined>();
  private readonly ranges: CellRange[];
  private readonly sheet: Sheet;

  constructor(
    private readonly host: EditHost,
    range: CellRange | CellRange[],
    private readonly mode: "contents" | "notes" | "formats" | "all" | "cut" = "contents",
  ) {
    this.ranges = asRanges(range);
    this.sheet = host.sheet();
  }

  do(): void {
    const sheet = this.sheet;
    this.before = snapshotRanges(sheet, this.ranges);
    this.rulesBefore = sheet.conditionalRules;
    if (this.mode === "all" || this.mode === "formats") {
      sheet.conditionalRules = clearRulesInRanges(this.rulesBefore, this.ranges);
    }
    for (const range of this.ranges) {
      range.each((ri, ci) => {
        const cell = cloneCell(sheet.rows.getCell(ri, ci));
        if (!cell) {
          return;
        }
        if (this.mode === "contents" || this.mode === "all" || this.mode === "cut") {
          delete cell.text;
          delete cell.value;
          delete cell.formulaResult;
          delete cell.cachedFormula;
          delete cell.xlsResultOnly;
          delete cell.hyperlink;
          delete cell.hyperlinkTooltip;
        }
        if (this.mode === "notes" || this.mode === "all") delete cell.note;
        if (this.mode === "notes" || this.mode === "all" || this.mode === "cut") delete cell.comment;
        if (this.mode === "formats" || this.mode === "all") delete cell.style;
        sheet.rows.setCell(ri, ci, cell);
      });
    }
    this.host.engine().recalculateAt(originsFromRanges(sheet, this.ranges));
    sheet.refreshFilterView();
    this.host.afterChange();
  }

  undo(): void {
    const sheet = this.sheet;
    sheet.restoreCells(this.before);
    sheet.conditionalRules = this.rulesBefore;
    this.host.engine().recalculateAt(originsFromRanges(sheet, this.ranges));
    sheet.refreshFilterView();
    this.host.afterChange();
  }
}
