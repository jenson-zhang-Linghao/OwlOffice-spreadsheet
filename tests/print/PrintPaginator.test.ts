import { describe, expect, it } from "vitest";
import { Sheet } from "../../src/model/Sheet";
import { readPageLayout } from "../../src/model/PageLayout";
import { columnBands, paginateSheet } from "../../src/print/PrintPaginator";
import { PrintSetup } from "../../src/print/PrintSetup";

describe("PrintPaginator", () => {
  it("prints one blank page when the sheet is empty", () => {
    const pages = paginateSheet(new Sheet("s"), new PrintSetup());
    expect(pages).toHaveLength(1);
    expect(pages[0]).toMatchObject({ sri: 0, sci: 0, eri: 0, eci: 0 });
  });

  it("keeps an oversized column on its own band", () => {
    const sheet = new Sheet("s");
    sheet.cols.setWidth(0, 400);
    sheet.cols.setWidth(1, 80);
    const bands = columnBands(sheet, 0, 1, 200);
    expect(bands).toEqual([
      { sci: 0, eci: 0 },
      { sci: 1, eci: 1 },
    ]);
  });

  it("includes the last column of the used range", () => {
    const sheet = new Sheet("s");
    sheet.rows.setCellText(0, 5, "end");
    const setup = new PrintSetup();
    setup.marginX = 30;
    const pages = paginateSheet(sheet, setup);
    expect(pages[pages.length - 1].eci).toBe(5);
  });

  it("fits more columns when scale is smaller", () => {
    const sheet = new Sheet("s");
    sheet.rows.setCellText(0, 20, "z");
    const full = new PrintSetup();
    full.scale = 1;
    const half = new PrintSetup();
    half.scale = 0.5;
    expect(paginateSheet(sheet, half).length).toBeLessThan(paginateSheet(sheet, full).length);
  });

  it("prints separate areas with repeating titles and breaks on both axes", () => {
    const sheet = new Sheet("s");
    const layout = readPageLayout({
      printAreas: ["B2:E5", "H8:H9"], repeatRows: [0, 0], repeatColumns: [0, 0],
      rowBreaks: [3], columnBreaks: [3], printHeadings: true,
      margins: { left: 24, right: 48, top: 12, bottom: 32 },
    });
    const setup = new PrintSetup(layout);
    const pages = paginateSheet(sheet, setup);
    expect(setup.contentWidth).toBe(setup.cssWidth - 72);
    expect(setup.contentHeight).toBe(setup.cssHeight - 44);
    expect(pages.map(({ sri, sci }) => [sri, sci])).toEqual([[1, 1], [3, 1], [1, 3], [3, 3], [7, 7]]);
    expect(pages.every(({ titleRows, titleColumns }) =>
      titleRows[0]?.index === 0 && titleColumns[0]?.index === 0)).toBe(true);
  });

  it("fits the specified pages and ignores manual breaks in fit mode", () => {
    const sheet = new Sheet("s");
    const layout = readPageLayout({
      paper: "A5", orientation: "portrait", printAreas: ["A1:Z60"],
      repeatRows: [0, 1], repeatColumns: [0, 0], fitWidth: 1, fitHeight: 1,
      rowBreaks: [4], columnBreaks: [2], printHeadings: true,
    });
    const pages = paginateSheet(sheet, new PrintSetup(layout));
    expect(pages).toHaveLength(1);
    expect(pages[0]).toMatchObject({ sri: 2, sci: 1, eri: 59, eci: 25 });
    expect(pages[0].scale).toBeLessThan(1);
  });
});
