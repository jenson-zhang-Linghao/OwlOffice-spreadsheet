import { describe, expect, it } from "vitest";
import { CellRange } from "../../src/model/CellRange";
import { Sheet } from "../../src/model/Sheet";
import { selectionStatsForRanges } from "../../src/ui/statusbar/selectionStats";

describe("status bar selection statistics", () => {
  it("counts text while including only numeric values in arithmetic", () => {
    const sheet = new Sheet("选区");
    sheet.rows.setCell(0, 0, { text: "7", value: 7 });
    sheet.rows.setCell(1, 0, { text: "=4*-2", value: -8 });
    sheet.rows.setCell(2, 0, { text: "25", style: sheet.addStyle({ numFmt: "@" }) });
    sheet.rows.setCell(3, 0, { text: '="10"', value: "10" });
    sheet.rows.setCell(4, 0, { text: " " });
    expect(selectionStatsForRanges(sheet, [CellRange.valueOf("A1:A7")])).toEqual({
      count: 5, numericCount: 2, sum: -1, min: -8, max: 7,
    });
  });

  it("skips filtered rows and counts overlapping ranges once", () => {
    const sheet = new Sheet("筛选");
    sheet.rows.setCellText(0, 0, "1");
    sheet.rows.setCellText(1, 0, "2");
    sheet.rows.setCellText(2, 0, "300");
    sheet.rows.setCellText(4, 0, "4");
    sheet.rows.setCellText(5, 1, "99");
    sheet.autoFilter.hiddenRows.add(2);
    expect(selectionStatsForRanges(sheet, [CellRange.valueOf("A1:A3"), CellRange.valueOf("A2:A5")])).toEqual({
      count: 3, numericCount: 3, sum: 7, min: 1, max: 4,
    });
  });
});
