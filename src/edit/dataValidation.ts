import type { Cell } from "../model/Cell";
import { CellRange } from "../model/CellRange";
import { subtractRange } from "../model/HomeStyles";
import { parseTypedInput } from "../model/InputParse";
import { isTextFormat } from "../model/NumberFormat";
import type { Sheet } from "../model/Sheet";
import type { Workbook } from "../model/Workbook";
import { validationAreas, validationAt, type DataValidation } from "../model/WorkbookMetadata";
import { validationOptions } from "../formula/validationOptions";
import { Evaluator, supportedExpression } from "../formula/Evaluator";
import { Lexer } from "../formula/Lexer";
import { Parser } from "../formula/Parser";
import { translateFormula } from "./fillSeries";

export function validationFormula(rule: DataValidation, ri: number, ci: number, name: string, expr = rule.formula1) {
  const origin = validationAreas(rule)[0];
  if (!origin || !expr || expr.startsWith('"')) return expr;
  return translateFormula("=" + expr, ri - origin.sri, ci - origin.sci, name).slice(1);
}

export function replaceValidation(rules: DataValidation[], range: CellRange, rule?: DataValidation): DataValidation[] {
  const next = rules.flatMap((item) => {
    const areas = validationAreas(item);
    if (!areas.some((area) => area.intersects(range))) return [item];
    const rest = areas.flatMap((area) => subtractRange(area, range));
    if (!rest.length) return [];
    const shift = (value?: string) => value && validationFormula(item, rest[0].sri, rest[0].sci, "", value);
    return [{ attributes: { ...item.attributes, sqref: rest.join(" ") },
      formula1: shift(item.formula1), formula2: shift(item.formula2) }];
  });
  if (rule) next.push({ ...rule, attributes: { ...rule.attributes, sqref: range.toString() } });
  return next;
}

export function isSupportedValidationFormula(text: string): boolean {
  try {
    return supportedExpression(new Parser(new Lexer(text.replace(/^=/, "")).tokenize()).parse());
  } catch {
    return false;
  }
}

export function numericInput(text: string): number | undefined {
  if (!text.trim()) return undefined;
  const value = parseTypedInput(text).value ?? Number(text);
  return Number.isFinite(value) ? value : undefined;
}

function compare(value: number, operator: string, a: number, b?: number): boolean {
  switch (operator) {
    case "between": return b === undefined || (value >= a && value <= b);
    case "notBetween": return b === undefined || value < a || value > b;
    case "equal": return value === a;
    case "notEqual": return value !== a;
    case "lessThan": return value < a;
    case "greaterThan": return value > a;
    case "lessThanOrEqual": return value <= a;
    case "greaterThanOrEqual": return value >= a;
    default: return true;
  }
}

export type IncomingCell = { ri: number; ci: number; text: string; value?: Cell["value"] };

// Validate a proposed edit or paste against a temporary view, before touching history.
export function invalidEntry(book: Workbook, sheet: Sheet, entries: IncomingCell[]): IncomingCell | undefined {
  if (!sheet.dataValidations.length) return;
  if (!entries.some(({ ri, ci }) => validationAt(sheet.dataValidations, ri, ci))) return;
  const proposed = new Map<string, Cell>();
  for (const { ri, ci, text, value } of entries) {
    const fmt = sheet.getCellStyle(ri, ci).numFmt;
    const parsed = parseTypedInput(text, fmt);
    proposed.set(ri + "," + ci, { text: parsed.text, style: sheet.getCell(ri, ci)?.style, value: value ?? parsed.value ??
      (isTextFormat(parsed.numFmt ?? fmt) ? undefined : numericInput(parsed.text)) });
  }
  const view: Sheet = Object.create(sheet);
  view.getCell = (ri, ci) => {
    const cell = proposed.get(ri + "," + ci) ?? sheet.getCell(ri, ci);
    // Evaluating references can update a formula cache. Keep those writes local to this check.
    return cell?.text?.startsWith("=") ? { ...cell } : cell;
  };
  const evaluator = new Evaluator(view, book.sheets.map((s) => s === sheet ? view : s),
    new Set(), { dirty: new Set(), computed: new Set() }, undefined, book);
  const lists = new Map<string, Set<string>>();
  const evaluate = (formula: string) => {
    try {
      const ast = new Parser(new Lexer(formula.replace(/^=/, "")).tokenize()).parse();
      if (supportedExpression(ast)) return evaluator.evaluate(ast);
    } catch { /* Leave unresolved imported rules for Excel. */ }
    return undefined;
  };
  const fails = ({ ri, ci }: IncomingCell, rule: DataValidation) => {
    const { type, operator = "between", allowBlank } = rule.attributes;
    const cell = proposed.get(ri + "," + ci)!;
    const text = cell.text ?? "";
    if (!text && (allowBlank === "1" || allowBlank === "true")) return false;
    const first = validationFormula(rule, ri, ci, sheet.name);
    if (!first) return false;
    if (type === "custom") {
      const result = evaluate(first);
      return result !== undefined && !(result === true || (typeof result === "number" && result !== 0));
    }
    const value = text.startsWith("=") && !isTextFormat(sheet.getCellStyle(ri, ci).numFmt)
      ? evaluate(text) : cell.value ?? text;
    if (type === "list") {
      let options = lists.get(first);
      if (!options) {
        options = new Set(validationOptions(book, view, first).map((entry) => entry.toLowerCase()));
        lists.set(first, options);
      }
      return options.size > 0 && !options.has(text.toLowerCase()) && !options.has(String(value).toLowerCase());
    }
    if (!["whole", "decimal", "date", "textLength"].includes(type)) return false;
    const n = type === "textLength" ? String(value ?? "").length : value;
    const a = evaluate(first);
    const second = rule.formula2 && validationFormula(rule, ri, ci, sheet.name, rule.formula2);
    const b = second ? evaluate(second) : undefined;
    if (typeof a !== "number") return false;
    return typeof n !== "number" || !Number.isFinite(n) || (type === "whole" && !Number.isInteger(n))
      || !compare(n, operator, a, typeof b === "number" ? b : undefined);
  };
  // A warning earlier in a paste cannot override a later blocking error.
  let advisory: IncomingCell | undefined;
  for (const entry of entries) {
    const rule = validationAt(sheet.dataValidations, entry.ri, entry.ci);
    if (!rule || ["0", "false"].includes(rule.attributes.showErrorMessage) || !fails(entry, rule)) continue;
    if (!["warning", "information"].includes(rule.attributes.errorStyle)) return entry;
    advisory ??= entry;
  }
  return advisory;
}
