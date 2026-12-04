import type { Sheet } from "../model/Sheet";
import type { Workbook } from "../model/Workbook";
import type { Ast } from "./Ast";
import { Lexer } from "./Lexer";
import { Parser } from "./Parser";

export function resolveNamedReference(
  workbook: Workbook | undefined, sheet: Sheet, name: string, scope?: string,
): Ast | undefined {
  const entry = workbook?.resolveName(name, sheet, scope);
  if (!entry) return;
  try {
    const ast = new Parser(new Lexer(entry.formula.replace(/^=/, "")).tokenize()).parse();
    if (!entry.scope) return ast;
    if ((ast.kind === "ref" || ast.kind === "range" || ast.kind === "spill") && !ast.sheet) {
      return { ...ast, sheet: entry.scope };
    }
    return ast;
  } catch {
    return;
  }
}
