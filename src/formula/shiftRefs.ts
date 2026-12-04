import { expr2xy, indexAt, stringAt, xy2expr } from "../shared/alphabet";
import { isFormula } from "../model/Cell";
import type { Sheet } from "../model/Sheet";
import type { Ast } from "./Ast";
import { Lexer } from "./Lexer";
import { Parser } from "./Parser";

export interface ShiftSpec {
  type: "row" | "column";
  index: number;
  count: number;
}

export function shiftFormula(text: string, spec: ShiftSpec): string {
  if (!isFormula(text)) {
    return text;
  }
  try {
    const ast = new Parser(new Lexer(text.slice(1)).tokenize()).parse();
    return `=${printAst(shiftAst(ast, spec))}`;
  } catch {
    return text;
  }
}

export function shiftSheetFormulas(sheet: Sheet, spec: ShiftSpec): void {
  sheet.rows.each((_ri, row) => {
    if (!row.cells) {
      return;
    }
    for (const cell of Object.values(row.cells)) {
      if (cell.text && isFormula(cell.text)) {
        cell.text = shiftFormula(cell.text, spec);
      }
    }
  });
}

function shiftAst(ast: Ast, spec: ShiftSpec): Ast {
  switch (ast.kind) {
    case "ref":
    case "spill":
      return { ...ast, value: shiftRef(ast.value, spec) };
    case "range":
      return {
        kind: "range",
        start: shiftRef(ast.start, spec),
        end: shiftRef(ast.end, spec),
        sheet: ast.sheet,
      };
    case "unary":
      return { kind: "unary", op: ast.op, expr: shiftAst(ast.expr, spec) };
    case "binary":
      return { kind: "binary", op: ast.op, left: shiftAst(ast.left, spec), right: shiftAst(ast.right, spec) };
    case "call":
      return { kind: "call", name: ast.name, args: ast.args.map((arg) => shiftAst(arg, spec)) };
    default:
      return ast;
  }
}

function shiftRef(ref: string, spec: ShiftSpec): string {
  if (ref === "#REF!") {
    return ref;
  }
  const columnOnly = /^[A-Z]+$/i.test(ref);
  if (columnOnly && spec.type === "row") return ref;
  const [ci, ri] = columnOnly ? [indexAt(ref), 0] : expr2xy(ref);
  const preserveAbsolute = (address: string): string => {
    if (ref.startsWith("$")) address = "$" + address;
    if (ref.slice(1).includes("$")) address = address.replace(/\d/, "$$$&");
    return address;
  };
  if (spec.type === "row") {
    if (spec.count < 0 && ri >= spec.index && ri < spec.index - spec.count) {
      return "#REF!";
    }
    if (ri >= spec.index) {
      const next = ri + spec.count;
      return next < 0 ? "#REF!" : preserveAbsolute(xy2expr(ci, next));
    }
    return ref;
  }
  if (spec.count < 0 && ci >= spec.index && ci < spec.index - spec.count) {
    return "#REF!";
  }
  if (ci >= spec.index) {
    const next = ci + spec.count;
    return next < 0 ? "#REF!" : columnOnly ? stringAt(next) : preserveAbsolute(xy2expr(next, ri));
  }
  return ref;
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
