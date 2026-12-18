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

export function validationAreas(rule: DataValidation): CellRange[] {
  let ranges = validationRanges.get(rule);
  if (!ranges) {
    ranges = (rule.attributes.sqref ?? "").trim().split(/\s+/).filter(Boolean).map(CellRange.valueOf);
    validationRanges.set(rule, ranges);
  }
  return ranges;
}

export function validationAt(rules: readonly DataValidation[], ri: number, ci: number): DataValidation | undefined {
  return rules.find((rule) => validationAreas(rule).some((range) => range.includes(ri, ci)));
}

export function listValidationAt(rules: readonly DataValidation[], ri: number, ci: number): DataValidation | undefined {
  const rule = validationAt(rules, ri, ci);
  return rule?.attributes.type === "list" && !["1", "true"].includes(rule.attributes.showDropDown) ? rule : undefined;
}
