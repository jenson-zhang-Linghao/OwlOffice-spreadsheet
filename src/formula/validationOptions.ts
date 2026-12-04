import { cellDisplay } from "../model/Cell";
import { CellRange } from "../model/CellRange";
import type { Sheet } from "../model/Sheet";
import type { Workbook } from "../model/Workbook";
import { expr2xy, indexAt } from "../shared/alphabet";
import { Lexer } from "./Lexer";
import { Parser } from "./Parser";
import { resolveNamedReference } from "./definedNames";

export function validationOptions(book: Workbook, sheet: Sheet, source: string | undefined): string[] {
  if (!source) return [];
  try {
    let ast = new Parser(new Lexer(source.trim().replace(/^=/, "")).tokenize()).parse();
    if (ast.kind === "string") return ast.value.split(",");
    if (ast.kind === "name") ast = resolveNamedReference(book, sheet, ast.value, ast.sheet) ?? ast;
    if (ast.kind !== "ref" && ast.kind !== "range") return [];
    const target = ast.sheet ? book.sheetNamed(ast.sheet) : sheet;
    if (!target) return [];
    const range = ast.kind === "ref" ? CellRange.valueOf(ast.value)
      : /^[A-Z]+$/i.test(ast.start) && /^[A-Z]+$/i.test(ast.end)
        ? new CellRange(0, indexAt(ast.start), target.rows.len - 1, indexAt(ast.end))
        : CellRange.valueOf(`${ast.start}:${ast.end}`);
    if (ast.kind === "range" && range.rowCount() > 1 && range.colCount() > 1) return [];
    const options = new Set<string>();
    // Large or open-ended sources need only their actual populated cells.
    if (range.rowCount() > 4096) {
      const matching: Array<{ ri: number; value: string }> = [];
      target.rows.each((ri) => {
        if (range.includes(ri, range.sci)) {
          const value = cellDisplay(target.getCell(ri, range.sci), target.getCellStyle(ri, range.sci));
          if (value) matching.push({ ri, value });
        }
      });
      matching.sort((a, b) => a.ri - b.ri).forEach(({ value }) => options.add(value));
    } else {
      range.each((ri, ci) => {
        const value = cellDisplay(target.getCell(ri, ci), target.getCellStyle(ri, ci));
        if (value) options.add(value);
      });
    }
    return [...options];
  } catch {
    return [];
  }
}

export function internalLinkLocation(book: Workbook, sheet: Sheet, link: string): { index: number; ri: number; ci: number } | undefined {
  try {
    let ast = new Parser(new Lexer(link.slice(1)).tokenize()).parse();
    if (ast.kind === "name") ast = resolveNamedReference(book, sheet, ast.value, ast.sheet) ?? ast;
    if (ast.kind !== "ref" && ast.kind !== "range") return;
    const other = ast.sheet ? book.sheetNamed(ast.sheet) : sheet;
    if (!other) return;
    const [ci, ri] = expr2xy(ast.kind === "ref" ? ast.value : ast.start);
    if (!Number.isFinite(ri) || ci < 0) return;
    return { index: book.sheets.indexOf(other), ri, ci };
  } catch {
    return;
  }
}
