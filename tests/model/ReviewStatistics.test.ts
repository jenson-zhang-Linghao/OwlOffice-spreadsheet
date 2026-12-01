import { expect, it } from "vitest";
import { CellRange } from "../../src/model/CellRange";
import { workbookStatistics } from "../../src/model/ReviewStatistics";
import { Workbook } from "../../src/model/Workbook";

it("counts stored sheet data and formulas separately from cell formatting and notes", () => {
  const workbook = Workbook.blank("当前");
  const sheet = workbook.active();
  sheet.rows.setCellText(0, 0, "0");
  sheet.rows.setCellText(0, 1, '=IF(A1=0,"","有数据")');
  sheet.rows.setCell(1, 0, { text: "=文字", style: sheet.addStyle({ numFmt: "@" }) });
  sheet.rows.setCell(6, 4, { note: "核对合计" });
  sheet.merge(CellRange.valueOf("B4:C4"));
  workbook.addSheet("其他").rows.setCellText(0, 0, "=1+1");
  workbook.setActive(0);

  expect(workbookStatistics(workbook)).toEqual({
    sheet: { lastCell: "E7", cells: 3, formulas: 1, notes: 1, comments: 0, tables: 0, charts: 0, images: 0 },
    book: { sheets: 2, cells: 4, formulas: 2, tables: 0, charts: 0 },
  });
});
