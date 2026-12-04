import { describe, expect, it } from "vitest";
import { ApplyBorderCommand } from "../../src/edit/ApplyBorderCommand";
import type { EditHost } from "../../src/edit/EditHost";
import { FormulaEngine } from "../../src/formula/FormulaEngine";
import { CellRange } from "../../src/model/CellRange";
import { Sheet } from "../../src/model/Sheet";
import { visibleBorder } from "../../src/render/MergeBorder";

function host(sheet: Sheet): EditHost {
  const engine = new FormulaEngine();
  return {
    sheet: () => sheet,
    engine: () => engine,
    afterChange() {},
  };
}

describe("ApplyBorderCommand", () => {
  it("applies the latest line to a shared edge and restores both sides on undo", () => {
    const sheet = new Sheet("s");
    const h = host(sheet);
    new ApplyBorderCommand(h, CellRange.valueOf("A1"), "thickBottom", "#111111").do();
    const next = new ApplyBorderCommand(h, CellRange.valueOf("A2"), "top", "#f20000", "dashed");
    next.do();
    expect(visibleBorder(sheet, 0, 0)?.bottom).toEqual(["dashed", "#f20000"]);
    expect(visibleBorder(sheet, 1, 0)?.top).toEqual(["dashed", "#f20000"]);
    next.undo();
    expect(visibleBorder(sheet, 0, 0)?.bottom).toEqual(["thick", "#111111"]);
    expect(sheet.rows.getCell(1, 0)).toBeUndefined();
  });

  it("combines a thin top and a double bottom without changing the left edge", () => {
    const sheet = new Sheet("s");
    const h = host(sheet);
    const range = CellRange.valueOf("A1:B2");
    new ApplyBorderCommand(h, range, "left", "#222222").do();
    new ApplyBorderCommand(h, range, "topDoubleBottom", "#008000", "dotted").do();
    expect(visibleBorder(sheet, 0, 0)).toMatchObject({
      top: ["thin", "#008000"], left: ["thin", "#222222"],
    });
    expect(visibleBorder(sheet, 1, 1)?.bottom).toEqual(["double", "#008000"]);
  });

  it("clears a shared border and diagonal sparsely without changing fill", () => {
    const sheet = new Sheet("s", 1048576);
    const h = host(sheet);
    const range = CellRange.valueOf("A2");
    sheet.applyStylePatch(range, { bgcolor: "#ffff00" });
    new ApplyBorderCommand(h, CellRange.valueOf("A1"), "bottom", "#111111").do();
    new ApplyBorderCommand(h, range, { diagonalUp: ["double", "#0000ff"] }, "#000000").do();
    const clear = new ApplyBorderCommand(h, CellRange.valueOf("A2:B1048576"), "none", "#000000");
    clear.do();
    expect(sheet.rows.getCell(0, 0)).toBeUndefined();
    expect(visibleBorder(sheet, 1, 0)).toBeUndefined();
    expect(sheet.getCellStyle(1, 0).bgcolor).toBe("#ffff00");
    clear.undo();
    expect(visibleBorder(sheet, 1, 0)?.diagonal?.up).toBe(true);
    expect(visibleBorder(sheet, 0, 0)?.bottom).toEqual(["thin", "#111111"]);
  });

  it("puts all four sides on a single cell", () => {
    const sheet = new Sheet("s");
    new ApplyBorderCommand(host(sheet), CellRange.cell(0, 0), "all", "#111111").do();
    const border = sheet.getCellStyle(0, 0).border;
    expect(border?.top?.[1]).toBe("#111111");
    expect(border?.right?.[1]).toBe("#111111");
    expect(border?.bottom?.[1]).toBe("#111111");
    expect(border?.left?.[1]).toBe("#111111");
  });

  it("draws outside of a merged block on every outer edge", () => {
    const sheet = new Sheet("s");
    sheet.merge(CellRange.valueOf("A1:B2"));
    new ApplyBorderCommand(host(sheet), CellRange.valueOf("A1:B2"), "outside", "#000000").do();
    const border = visibleBorder(sheet, 0, 0);
    expect(border?.top).toBeTruthy();
    expect(border?.right).toBeTruthy();
    expect(border?.bottom).toBeTruthy();
    expect(border?.left).toBeTruthy();
  });

  it("clears borders", () => {
    const sheet = new Sheet("s");
    const h = host(sheet);
    new ApplyBorderCommand(h, CellRange.cell(0, 0), "all", "#000").do();
    new ApplyBorderCommand(h, CellRange.cell(0, 0), "none", "#000").do();
    expect(sheet.getCellStyle(0, 0).border).toBeUndefined();
  });
});
