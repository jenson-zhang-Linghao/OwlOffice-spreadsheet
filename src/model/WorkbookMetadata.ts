import { CellRange } from "./CellRange";

export interface DefinedName {
  name: string;
  formula: string;
  scope?: string;
  hidden?: string;
  comment?: string;
}

export interface DataValidation {
  attributes: Record<string, string>;
  formula1?: string;
  formula2?: string;
}

const validationRanges = new WeakMap<DataValidation, CellRange[]>();

export function listValidationAt(rules: readonly DataValidation[], ri: number, ci: number): DataValidation | undefined {
  return rules.find((rule) => {
    const { type, showDropDown, sqref } = rule.attributes;
    if (type !== "list" || showDropDown === "1" || showDropDown === "true" || !sqref) return false;
    let ranges = validationRanges.get(rule);
    if (!ranges) {
      ranges = sqref.trim().split(/\s+/).filter(Boolean).map(CellRange.valueOf);
      validationRanges.set(rule, ranges);
    }
    return ranges.some((range) => range.includes(ri, ci));
  });
}
