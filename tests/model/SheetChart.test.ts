import { describe, expect, it } from "vitest";
import { WorkbookReader } from "../../src/io/json/WorkbookReader";
import { WorkbookWriter } from "../../src/io/json/WorkbookWriter";
import { ChangeChartCommand } from "../../src/edit/ChangeChartCommand";
import { InsertRowCommand } from "../../src/edit/InsertRowCommand";
import { FormulaEngine } from "../../src/formula/FormulaEngine";
import { CellRange } from "../../src/model/CellRange";
import { chartDataForKind, guessChartSource, resolveChartData, type SheetChart } from "../../src/model/SheetChart";
import { Workbook } from "../../src/model/Workbook";

const definition: SheetChart = {
  id: 3, kind: "column", title: "月度销售", legend: true,
  ref: "A1:C4", direction: "columns", headers: true, categories: true,
  bounds: { x: 340, y: 20, width: 460, height: 280 },
};

describe("sheet charts", () => {
  it("uses live values and formula results, keeps empty points and respects text formats", () => {
    const book = Workbook.blank();
    const sheet = book.active();
    [
      ["月份", "产品一", "产品二"],
      ["一月", "12", "-2"],
      ["二月", "=B2+8", "18"],
      ["三月", "", "23"],
    ].forEach((row, ri) => row.forEach((value, ci) => sheet.rows.setCellText(ri, ci, value)));
    sheet.applyStylePatch(CellRange.valueOf("C4"), { numFmt: "@" });
    const engine = new FormulaEngine();
    engine.recalculate(sheet);
    expect(guessChartSource(sheet, CellRange.valueOf("A1:C4"))).toEqual({
      ref: "A1:C4", direction: "columns", headers: true, categories: true,
    });
    const data = resolveChartData(sheet, definition);
    expect(data.labels).toEqual(["一月", "二月", "三月"]);
    expect(data.series).toMatchObject([
      { name: "产品一", valueRef: "B2:B4", values: [12, 20, null] },
      { name: "产品二", valueRef: "C2:C4", values: [-2, 18, null] },
    ]);
    expect(chartDataForKind("pie", { ...data, series: [data.series[1]] }).series[0].values).toEqual([null, 18, null]);
    sheet.rows.setCellText(1, 1, "40");
    engine.recalculate(sheet);
    expect(resolveChartData(sheet, definition).series[0].values).toEqual([40, 48, null]);
    const horizontal = resolveChartData(sheet, { ...definition, direction: "rows" });
    expect(horizontal.labels).toEqual(["产品一", "产品二"]);
    expect(horizontal.series[0]).toMatchObject({ name: "一月", values: [40, -2] });
  });

  it("uses the first numeric column as X values in a scatter chart", () => {
    const sheet = Workbook.blank().active();
    [["温度", "产量"], ["12", "7"], ["20", "19"], ["26", "24"]].forEach((row, ri) => {
      row.forEach((value, ci) => sheet.rows.setCellText(ri, ci, value));
    });
    new FormulaEngine().recalculate(sheet);
    const source = guessChartSource(sheet, CellRange.valueOf("A1:B4"), "scatter");
    const data = resolveChartData(sheet, source);
    expect(data.categoryNumbers).toEqual([12, 20, 26]);
    expect(data.series.map((series) => series.values)).toEqual([[7, 19, 24]]);
  });

  it("roundtrips chart definitions and keeps their references aligned when rows move", () => {
    const book = Workbook.blank();
    const sheet = book.active();
    const engine = new FormulaEngine();
    const host = { sheet: () => sheet, engine: () => engine, afterChange: () => {} };
    const insertChart = new ChangeChartCommand(sheet, definition.id, definition, host.afterChange);
    insertChart.do();
    const loaded = new WorkbookReader().read(new WorkbookWriter().write(book));
    expect(loaded.active().charts).toEqual([definition]);
    const insertRow = new InsertRowCommand(host, 0, 1);
    insertRow.do();
    expect(sheet.charts[0].ref).toBe("A2:C5");
    insertRow.undo();
    expect(sheet.charts[0].ref).toBe("A1:C4");
    insertChart.undo();
    expect(sheet.charts).toEqual([]);
    insertChart.do();
    expect(sheet.charts).toEqual([definition]);
  });
});
