import { describe, expect, it } from "vitest";
import { canInsertFormulaReference, formulaArgumentHint, formulaSuggestions } from "../../src/formula/formulaAssistance";

describe("formula assistance", () => {
  it("offers function names for the token under the caret, including inside a nested formula", () => {
    const text = "=IF(A1,SuMIF(B2:B3,1),0)";
    const suggestions = formulaSuggestions(text, text.indexOf("SuMIF") + 2)!;
    expect(suggestions.items.slice(0, 3).map((item) => item.name)).toEqual(["SUM", "SUMIF", "SUMIFS"]);
    expect(text.slice(suggestions.start, suggestions.end)).toBe("SuMIF");
    expect(formulaSuggestions('=IF(A1,"SU")', 10)).toBeUndefined();
    expect(formulaSuggestions("=SUM!A1", 3)).toBeUndefined();
    expect(formulaSuggestions("SUM", 3)).toBeUndefined();
  });

  it("tracks nested calls and ignores separators inside quoted text and subexpressions", () => {
    const nested = '=IF(A1="x,y",XLOOKUP(A2, B2:B4, ';
    expect(formulaArgumentHint(nested, nested.length)).toMatchObject({ name: "XLOOKUP", active: 2 });
    const outer = '=IF(A1="x,y",(MAX(2,3)+4),';
    expect(formulaArgumentHint(outer, outer.length)).toMatchObject({ name: "IF", active: 2 });
  });

  it("allows pointing only where a reference can be inserted", () => {
    for (const text of ["=", "=SUM(", "=A1+", "=SUM(A1,"]) {
      expect(canInsertFormulaReference(text, text.length)).toBe(true);
    }
    expect(canInsertFormulaReference("=SUM(A1)", 1)).toBe(false);
    expect(canInsertFormulaReference('="a+', 4)).toBe(false);
    expect(canInsertFormulaReference("=SUM(A1)", 0)).toBe(false);
  });
});
