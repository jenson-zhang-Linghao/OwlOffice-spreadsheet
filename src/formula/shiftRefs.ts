import { shiftStyledRanges } from "../model/HomeStyles";
import { indexAt, stringAt } from "../shared/alphabet";
import { isFormula } from "../model/Cell";
import { cellIsFormula } from "../model/InputParse";
import type { Workbook } from "../model/Workbook";
import type { Sheet } from "../model/Sheet";
import type { Ast } from "./Ast";
import { Lexer } from "./Lexer";
import { Parser } from "./Parser";

export interface ShiftSpec {
  type: "row" | "column";
  index: number;
  count: number;
}

// Keep the source text intact, including unsupported Excel functions, quoted strings,
// structured references and workbook-qualified references.
const tokens = /"(?:[^"]|"")*"|\[[^\]]*\](?:[\p{L}\d_.]+![\w$:]+)?|(?<![\p{L}\d_.!$])(?:('(?:[^']|'')+'|[\p{L}\d_.]+)!)?(\$?[a-z]{1,3}\$?[1-9]\d{0,6}(?::\$?[a-z]{1,3}\$?[1-9]\d{0,6})?|\$?[a-z]{1,3}:\$?[a-z]{1,3}|\$?[1-9]\d{0,6}:\$?[1-9]\d{0,6})(#?)(?![\p{L}\d_.!$(])/giu;

function shiftAddress(address: string, spec: ShiftSpec): string {
  const { index, count, type } = spec;
  const row = type === "row";
  const parts = address.split(":");
  const pattern = row ? /\d+$/ : /[a-z]+/i;
  const coordinates = parts.map((part) => part.match(pattern)?.[0]);
  if (!coordinates[0]) return address;
  const values = coordinates.map((coord) => row ? Number(coord) - 1 : indexAt(coord!));
  const limit = row ? 1048576 : 16384;
  if (values.some((v) => v >= limit)) return address;
  const first = Math.min(...values);
  const last = Math.max(...values);
  if (last < index) return address;
  if (count < 0 && first >= index && last < index - count) return "#REF!";
  const shifted = values.map((v) => {
    if (v < index) return v;
    if (count < 0 && v < index - count) return v === first ? index : index - 1;
    return v + count;
  });
  if (shifted.some((v) => v >= limit)) return "#REF!";
  return parts.map((part, i) => part.replace(pattern, row ? String(shifted[i] + 1) : stringAt(shifted[i]))).join(":");
}

function rewrite(text: string, owner: string, target: string, spec?: ShiftSpec): string {
  return text.replace(tokens, (raw, prefix: string | undefined, address: string | undefined, spill: string) => {
    if (!address) return raw;
    const name = prefix?.startsWith("'") ? prefix.slice(1, -1).replaceAll("''", "'") : prefix;
    if ((name ?? owner).toLowerCase() !== target) return raw;
    if (!spec) return "#REF!";
    const shifted = shiftAddress(address, spec);
    if (shifted === "#REF!") return shifted;
    return (prefix ? prefix + "!" : "") + shifted + spill;
  });
}

export function shiftFormula(text: string, spec: ShiftSpec): string {
  if (!isFormula(text)) return text;
  const shifted = rewrite(text, "", "", spec);
  try {
    const ast = new Parser(new Lexer(shifted.slice(1)).tokenize()).parse();
    return `=${printAst(ast)}`;
  } catch {
    return shifted;
  }
}

// The edit command already snapshots the edited sheet's rows. For other sheets
// record only changed addresses, as later commands may replace the cell objects.
export function shiftSheetFormulas(sheet: Sheet, spec?: ShiftSpec, book?: Workbook): () => void {
  const target = sheet.name.toLowerCase();
  const undo: Array<() => void> = [];
  // Raw BIFF token addresses cannot follow insertions or deletions safely.
  if (spec && sheet.xlsLocalFormulas.size) {
    const local = sheet.xlsLocalFormulas;
    sheet.xlsLocalFormulas = new Map();
    undo.push(() => { sheet.xlsLocalFormulas = local; });
  }
  if (book) {
    const names = book.definedNames;
    book.definedNames = names.map((entry) => ({
      ...entry, formula: rewrite(entry.formula, entry.scope ?? "", target, spec),
    }));
    undo.push(() => { book.definedNames = names; });
  }
  for (const owner of book?.sheets ?? [sheet]) {
    const change = (text: string) => rewrite(text, owner.name, target, spec);
    const charts = owner.xlsCharts;
    if (charts.length && sheet.xlsSourceIndex !== undefined) {
      owner.xlsCharts = charts.map(chart => ({
        ...chart,
        references: chart.references.map(link => {
          if (link.index !== sheet.xlsSourceIndex || !link.ref) return link;
          const shifted = spec && shiftStyledRanges([link], spec.type, spec.index, spec.count)[0];
          return shifted ?? { ...link, ref: "" };
        }),
      }));
      undo.push(() => { owner.xlsCharts = charts; });
    }
    const validations = owner.dataValidations;
    owner.dataValidations = validations.flatMap((rule) => {
      const attributes = { ...rule.attributes };
      if (owner === sheet && attributes.sqref && spec) {
        attributes.sqref = attributes.sqref.split(/\s+/).map(change).filter((ref) => ref !== "#REF!").join(" ");
        if (!attributes.sqref) return [];
      }
      return [{ attributes, formula1: rule.formula1 && change(rule.formula1), formula2: rule.formula2 && change(rule.formula2) }];
    });
    undo.push(() => { owner.dataValidations = validations; });
    const rules = owner.conditionalRules;
    owner.conditionalRules = rules.map((rule) => rule.kind === "expression" && typeof rule.first === "string"
      ? { ...rule, first: change(rule.first) } : rule);
    if (owner !== sheet) undo.push(() => { owner.conditionalRules = rules; });
    owner.rows.each((ri, row) => {
      if (!row.cells) return;
      for (const [column, cell] of Object.entries(row.cells)) {
        const ci = Number(column);
        const { text, hyperlink } = cell;
        const next = text?.startsWith("=") && cellIsFormula(cell, owner.rawStyle(ri, ci)) ? change(text) : text;
        const link = hyperlink?.startsWith("#") ? "#" + change(hyperlink.slice(1)) : hyperlink;
        if (text === next && link === hyperlink) continue;
        if (owner !== sheet && spec) {
          const original = { ...cell };
          undo.push(() => owner.rows.setCell(ri, ci, original));
        }
        if (cell.cachedFormula && cell.cachedFormula === text) {
          if (next?.includes("#REF!") && !text?.includes("#REF!")) {
            cell.value = "#REF!";
            cell.formulaResult = "error";
          }
          cell.cachedFormula = next;
        }
        cell.text = next;
        cell.hyperlink = link;
      }
    });
  }
  return () => { for (const restore of undo) restore(); };
}

function printSheetRef(sheet: string | undefined, ref: string): string {
  if (!sheet) {
    return ref;
  }
  const quoted = /^[A-Za-z_][A-Za-z0-9_]*$/.test(sheet)
    ? sheet
    : `'${sheet.replaceAll("'", "''")}'`;
  return `${quoted}!${ref}`;
}

function printAst(ast: Ast, operand = false): string {
  switch (ast.kind) {
    case "number":
      return String(ast.value);
    case "string":
      return `"${ast.value.replaceAll('"', '""')}"`;
    case "error":
      return ast.value;
    case "missing":
      return "";
    case "ref":
      return ast.value === "#REF!" ? "#REF!" : printSheetRef(ast.sheet, ast.value);
    case "name":
      return printSheetRef(ast.sheet, ast.value);
    case "spill":
      return ast.value === "#REF!" ? "#REF!" : printSheetRef(ast.sheet, `${ast.value}#`);
    case "range":
      return ast.start === "#REF!" || ast.end === "#REF!" ? "#REF!" : printSheetRef(ast.sheet, `${ast.start}:${ast.end}`);
    case "unary": {
      const expr = printAst(ast.expr, true);
      const text = ast.op === "%" ? `${expr}%` : `${ast.op}${expr}`;
      return operand ? `(${text})` : text;
    }
    case "binary": {
      const text = `${printAst(ast.left, true)}${ast.op}${printAst(ast.right, true)}`;
      return operand ? `(${text})` : text;
    }
    case "call":
      return `${ast.name}(${ast.args.map((arg) => printAst(arg)).join(",")})`;
  }
}
