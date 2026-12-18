import { expr2xy, indexAt } from "../shared/alphabet";
import { isFormula, type Cell } from "../model/Cell";
import { isTextFormat } from "../model/NumberFormat";
import { CellRange } from "../model/CellRange";
import type { Sheet } from "../model/Sheet";
import type { Workbook } from "../model/Workbook";
import { spillRange, type SpillEntry } from "../model/FormulaSpills";
import type { Ast } from "./Ast";
import { resolveNamedReference } from "./definedNames";
import { isSpillFunction } from "./dynamicArrays";
import { arrayError, uniqueMatrix } from "./unique";
import { FORMULA_ITEMS } from "./FormulaInsert";
import { FormulaError } from "./FormulaError";
import {
  FUNCTIONS,
  compareLookup,
  errorValue,
  excelLogical,
  isErrorValue,
  type FormulaErrorValue,
  matchCriteria,
  matchesWildcard,
  toNumber,
  type FormulaValue,
} from "./functions";
import { findTables, parseCrossCellRef, parsePivotPairs } from "./getPivotData";
import { Lexer } from "./Lexer";
import { Parser } from "./Parser";

export { FormulaError };

const sheetIds = new WeakMap<Sheet, string>();
let sheetSeq = 0;

export function sheetEvalId(sheet: Sheet): string {
  return sheetId(sheet);
}

function sheetId(sheet: Sheet): string {
  let id = sheetIds.get(sheet);
  if (!id) {
    sheetSeq += 1;
    id = `s${sheetSeq}`;
    sheetIds.set(sheet, id);
  }
  return id;
}

export type EvalCachePolicy = {
  dirty: Set<string>;
  computed: Set<string>;
};

const supportedCalls = new Set([...Object.keys(FUNCTIONS), ...FORMULA_ITEMS.map(({ name }) => name), "GETPIVOTDATA"]);

// Check the whole expression before evaluation. IFERROR can otherwise conceal
// an unsupported inner function and overwrite a valid Excel result.
export function supportedExpression(ast: Ast): boolean {
  switch (ast.kind) {
    case "call": return supportedCalls.has(ast.name) && ast.args.every(supportedExpression);
    case "binary": return supportedExpression(ast.left) && supportedExpression(ast.right);
    case "unary": return supportedExpression(ast.expr);
    default: return true;
  }
}

export class Evaluator {
  constructor(
    private readonly sheet: Sheet,
    private readonly tables: Sheet[] = [sheet],
    private readonly visiting = new Set<string>(),
    private readonly cachePolicy?: EvalCachePolicy,
    private readonly parseAst?: (body: string) => Ast,
    private readonly workbook?: Workbook,
    private readonly visitingNames = new Set<string>(),
  ) {}

  evaluate(ast: Ast): FormulaValue {
    const value = this.visit(ast);
    return value === null && ast.kind === "ref" ? 0 : value;
  }

  cellValue(ri: number, ci: number): FormulaValue {
    const key = `${sheetId(this.sheet)}:${ri},${ci}`;
    if (this.visiting.has(key)) {
      return errorValue("#CIRCLE!");
    }
    const cell = this.sheet.getCell(ri, ci);
    if (this.sheet.spills.get(ri, ci) || this.sheet.spills.atAnchor(ri, ci)) {
      return cell?.value === undefined ? null : cachedFormulaValue(cell.value, cell.formulaResult);
    }
    const text = cell?.text ?? "";
    const textFormat = isTextFormat(this.sheet.cellNumberFormat(cell));
    if (!isFormula(text) || textFormat) {
      if (text === "") {
        return null;
      }
      if (textFormat) return text;
      if ((cell?.formulaResult === "boolean" || cell?.formulaResult === "error") && cell.value !== undefined) {
        return cachedFormulaValue(cell.value, cell.formulaResult);
      }
      if (typeof cell?.value === "number" && Number.isFinite(cell.value)) {
        return cell.value;
      }
      const n = Number(text);
      return Number.isFinite(n) && text.trim() !== "" ? n : text;
    }
    if (cell?.cachedFormula === text && cell.value !== undefined) {
      return cachedFormulaValue(cell.value, cell.formulaResult);
    }
    if (this.cachePolicy && !this.cachePolicy.dirty.has(key) && cell?.value !== undefined) {
      return cachedFormulaValue(cell.value, cell.formulaResult);
    }
    if (this.cachePolicy?.computed.has(key) && cell?.value !== undefined) {
      return cachedFormulaValue(cell.value, cell.formulaResult);
    }
    this.visiting.add(key);
    try {
      const ast = this.parseAst ? this.parseAst(text.slice(1)) : new Parser(new Lexer(text.slice(1)).tokenize()).parse();
      const value = ast.kind === "call" && isSpillFunction(ast.name)
        ? this.spillArray(ri, ci, this.arrayFunction(ast.name, ast.args)) : this.evaluate(ast);
      if (cell) storeFormulaValue(cell, value);
      this.cachePolicy?.computed.add(key);
      return value;
    } catch (error) {
      const code = error instanceof FormulaError ? error.code : "#VALUE!";
      if (cell) storeFormulaValue(cell, errorValue(code));
      this.cachePolicy?.computed.add(key);
      return errorValue(code);
    } finally {
      this.visiting.delete(key);
    }
  }

  argValues(ast: Ast): FormulaValue[] {
    if (ast.kind === "range") {
      return this.rangeValues(ast.start, ast.end, ast.sheet);
    }
    if (ast.kind === "name" || ast.kind === "spill" || (ast.kind === "call" && isSpillFunction(ast.name))) {
      return this.argMatrix(ast).flat();
    }
    return [this.visit(ast)];
  }

  private visit(ast: Ast): FormulaValue {
    switch (ast.kind) {
      case "number":
        return Number.isFinite(ast.value) ? ast.value : errorValue("#NUM!");
      case "string":
        return ast.value;
      case "error":
        return errorValue(ast.value);
      case "missing":
        return null;
      case "ref":
        return this.refValue(ast.value, ast.sheet);
      case "name":
        return this.withName(ast, (value) => this.visit(value), (code) => errorValue(code)) ?? 0;
      case "spill":
        return this.spillMatrix(ast.value, ast.sheet)[0][0];
      case "range":
        return errorValue("#VALUE!");
      case "unary": {
        const value = this.visit(ast.expr);
        if (isErrorValue(value)) return value;
        const number = asNumber(value);
        if (number === null) return errorValue("#VALUE!");
        return ast.op === "%" ? number / 100 : ast.op === "-" ? -number : number;
      }
      case "binary": {
        const left = this.visit(ast.left);
        if (isErrorValue(left)) return left;
        const right = this.visit(ast.right);
        if (isErrorValue(right)) return right;
        return this.binary(ast.op, left, right);
      }
      case "call":
        return this.call(ast.name, ast.args);
    }
  }

  private refValue(ref: string, sheetName?: string): FormulaValue {
    if (ref === "#REF!") {
      return errorValue("#REF!");
    }
    const [ci, ri] = expr2xy(ref);
    const target = this.evaluatorFor(sheetName);
    if (!(target instanceof Evaluator)) return target;
    return target.cellValue(ri, ci);
  }

  private rangeValues(start: string, end: string, sheetName?: string): FormulaValue[] {
    return this.rangeMatrix(start, end, sheetName).flat();
  }

  private evaluatorFor(sheetName?: string): Evaluator | FormulaErrorValue {
    if (!sheetName) {
      return this;
    }
    const target = findLocalSheet(this.tables, this.sheet, sheetName);
    if (!target) {
      return errorValue("#REF!");
    }
    if (target === this.sheet) {
      return this;
    }
    return new Evaluator(
      target,
      this.tables,
      this.visiting,
      this.cachePolicy,
      this.parseAst,
      this.workbook,
      this.visitingNames,
    );
  }

  private call(name: string, args: Ast[]): FormulaValue {
    if (isSpillFunction(name)) return this.arrayFunction(name, args)[0][0];
    if (name === "IF") return this.callIf(args);
    if (name === "IFS") return this.callIfs(args);
    if (name === "IFERROR") return this.callIfError(args);
    if (name === "IFNA") return this.callIfNa(args);
    if (name === "AND") return this.callAnd(args);
    if (name === "OR") return this.callOr(args);
    if (name === "SWITCH") return this.callSwitch(args);
    if (name === "CHOOSE") return this.callChoose(args);
    if (name === "SUMIF") return this.callSumIf(args);
    if (name === "SUMIFS" || name === "COUNTIFS" || name === "AVERAGEIFS") return this.callMultiCriteria(name, args);
    if (name === "COUNTIF") return this.callCountIf(args);
    if (name === "AVERAGEIF") return this.callAverageIf(args);
    if (name === "INDEX") return this.callIndex(args);
    if (name === "MATCH") return this.callMatch(args);
    if (name === "VLOOKUP") return this.callVlookup(args);
    if (name === "XLOOKUP") return this.callXlookup(args);
    if (name === "SUMPRODUCT") return this.callSumProduct(args);
    if (name === "GETPIVOTDATA") return this.callGetPivotData(args);
    const fn = FUNCTIONS[name];
    if (!fn) {
      return errorValue("#NAME?");
    }
    return fn(args.map((arg) => this.argValues(arg)), args.map((arg) =>
      arg.kind === "ref" || arg.kind === "range" || arg.kind === "name" || arg.kind === "spill"));
  }

  private callGetPivotData(args: Ast[]): FormulaValue {
    if (args.length < 2) {
      return errorValue("#VALUE!");
    }
    const refRaw = this.scalar(args[0]);
    if (isErrorValue(refRaw)) {
      return refRaw;
    }
    const pairs: string[] = [];
    for (let i = 1; i < args.length; i += 1) {
      const value = this.scalar(args[i]);
      if (isErrorValue(value)) {
        return value;
      }
      pairs.push(value === null ? "" : String(value));
    }
    let query;
    try {
      query = parsePivotPairs(pairs);
    } catch (error) {
      if (error instanceof FormulaError) {
        return errorValue(error.code);
      }
      throw error;
    }
    const located = parseCrossCellRef(String(refRaw));
    const matches = findTables(this.tables, query.name, query.filters, located.sheet ?? query.sheet);
    const target = matches[0];
    if (!target) {
      return errorValue("#N/A");
    }
    const [ci, ri] = expr2xy(located.ref);
    if (!located.ref || ci < 0 || ri < 0) {
      return errorValue("#REF!");
    }
    const evaluator = target === this.sheet ? this : new Evaluator(
      target,
      this.tables,
      this.visiting,
      this.cachePolicy,
      this.parseAst,
      this.workbook,
      this.visitingNames,
    );
    return evaluator.cellValue(ri, ci);
  }

  private scalar(ast: Ast): FormulaValue {
    const values = this.argValues(ast);
    return values[0] ?? null;
  }

  private rangeMatrix(start: string, end: string, sheetName?: string): FormulaValue[][] {
    if (start === "#REF!" || end === "#REF!") {
      return [[errorValue("#REF!")]];
    }
    const target = this.evaluatorFor(sheetName);
    if (!(target instanceof Evaluator)) return [[target]];
    if (isColumnRef(start) || isColumnRef(end)) {
      const startCol = isColumnRef(start) ? indexAt(start) : expr2xy(start)[0];
      const endCol = isColumnRef(end) ? indexAt(end) : expr2xy(end)[0];
      const startRow = isColumnRef(start) ? 0 : expr2xy(start)[1];
      const endRow = isColumnRef(end) ? usedMaxRow(target.sheet) : expr2xy(end)[1];
      return this.fillMatrix(target, startRow, endRow, startCol, endCol);
    }
    const range = CellRange.valueOf(`${start}:${end}`);
    const grid: FormulaValue[][] = [];
    for (let ri = range.sri; ri <= range.eri; ri += 1) {
      const row: FormulaValue[] = [];
      for (let ci = range.sci; ci <= range.eci; ci += 1) {
        row.push(target.cellValue(ri, ci));
      }
      grid.push(row);
    }
    return grid;
  }

  private fillMatrix(target: Evaluator, startRow: number, endRow: number, startCol: number, endCol: number): FormulaValue[][] {
    const grid: FormulaValue[][] = [];
    for (let ri = Math.min(startRow, endRow); ri <= Math.max(startRow, endRow); ri += 1) {
      const row: FormulaValue[] = [];
      for (let ci = Math.min(startCol, endCol); ci <= Math.max(startCol, endCol); ci += 1) {
        row.push(target.cellValue(ri, ci));
      }
      grid.push(row);
    }
    return grid;
  }

  private argMatrix(ast: Ast): FormulaValue[][] {
    if (ast.kind === "range") {
      return this.rangeMatrix(ast.start, ast.end, ast.sheet);
    }
    if (ast.kind === "name") return this.withName(ast, (value) => this.argMatrix(value), (code) => [[errorValue(code)]]);
    if (ast.kind === "spill") return this.spillMatrix(ast.value, ast.sheet);
    if (ast.kind === "call" && isSpillFunction(ast.name)) return this.arrayFunction(ast.name, ast.args);
    return [[this.visit(ast)]];
  }

  private withName<T>(ast: Extract<Ast, { kind: "name" }>, use: (value: Ast) => T, fail: (code: string) => T): T {
    const key = `${sheetId(this.sheet)}:${ast.sheet ?? ""}!${ast.value}`;
    if (this.visitingNames.has(key)) return fail("#CIRCLE!");
    const resolved = resolveNamedReference(this.workbook, this.sheet, ast.value, ast.sheet);
    if (!resolved) return fail("#NAME?");
    this.visitingNames.add(key);
    try {
      return use(resolved);
    } finally {
      this.visitingNames.delete(key);
    }
  }

  private callUnique(args: Ast[]): FormulaValue[][] {
    if (!args.length || args.length > 3 || args[0].kind === "missing") return [[errorValue("#VALUE!")]];
    const byColumn = excelLogical(args[1] ? this.scalar(args[1]) : false);
    const exactlyOnce = excelLogical(args[2] ? this.scalar(args[2]) : false);
    if (isErrorValue(byColumn)) return [[byColumn]];
    if (isErrorValue(exactlyOnce)) return [[exactlyOnce]];
    return uniqueMatrix(this.argMatrix(args[0]), byColumn, exactlyOnce);
  }

  private arrayFunction(name: string, args: Ast[]): FormulaValue[][] {
    if (name === "UNIQUE") return this.callUnique(args);
    if (!args[0] || args[0].kind === "missing" || args.length > 4) return [[errorValue("#VALUE!")]];
    const params = [0, 1, 2, 3].map((index) => {
      const arg = args[index];
      return arg && arg.kind !== "missing" ? this.scalar(arg) : 1;
    });
    const failure = params.find(isErrorValue);
    if (failure) return [[failure]];
    const numbers = params.map(asNumber);
    if (numbers.some((number) => number === null)) return [[errorValue("#VALUE!")]];
    const [rowCount, columnCount, start, step] = numbers as number[];
    const rows = Math.trunc(rowCount);
    const cols = Math.trunc(columnCount);
    if (rows < 1 || cols < 1) return [[errorValue("#VALUE!")]];
    if (rows > 1048576 || cols > 16384) return [[errorValue("#SPILL!")]];
    if (rows * cols > 1048576) return [[errorValue("#NUM!")]];
    return Array.from({ length: rows }, (_, ri) => Array.from({ length: cols }, (_, ci) => {
      const value = start + (ri * cols + ci) * step;
      return Number.isFinite(value) ? value : errorValue("#NUM!");
    }));
  }

  private spillArray(ri: number, ci: number, values: FormulaValue[][]): FormulaValue {
    const entry: SpillEntry = { ri, ci, cells: [] };
    const sheet = this.sheet;
    if (arrayError(values)) {
      sheet.spills.set(entry);
      return values[0][0];
    }
    const bounds = new CellRange(ri, ci, ri + values.length - 1, ci + values[0].length - 1);
    let blocked = bounds.eri >= 1048576 || bounds.eci >= 16384 || sheet.merges.intersects(bounds)
      || sheet.styledTables.some(({ ref }) => CellRange.valueOf(ref).intersects(bounds));
    if (!blocked) {
      bounds.each((row, col) => {
        if (row === ri && col === ci) return;
        const cell = sheet.getCell(row, col);
        if (cell?.text || cell?.value !== undefined || sheet.spills.get(row, col)) blocked = true;
      });
    }
    if (blocked) {
      sheet.spills.set(entry);
      return errorValue("#SPILL!");
    }
    entry.cells = values.map((row) => row.map((value) => {
      const cell: Cell = {};
      storeFormulaValue(cell, value);
      return cell;
    }));
    const range = spillRange(entry);
    sheet.rows.len = Math.max(sheet.rows.len, range.eri + 1);
    sheet.cols.len = Math.max(sheet.cols.len, range.eci + 1);
    sheet.spills.set(entry);
    return values[0][0];
  }

  private spillMatrix(ref: string, sheetName?: string): FormulaValue[][] {
    const target = this.evaluatorFor(sheetName);
    if (!(target instanceof Evaluator)) return [[target]];
    const [ci, ri] = expr2xy(ref);
    const value = target.cellValue(ri, ci);
    const entry = target.sheet.spills.atAnchor(ri, ci);
    if (!entry?.cells.length) return [[isErrorValue(value) ? value : errorValue("#REF!")]];
    return entry.cells.map((row) => row.map((cell) => cachedFormulaValue(cell.value ?? "", cell.formulaResult)));
  }

  private callIf(args: Ast[]): FormulaValue {
    if (args.length < 2 || args.length > 3) return errorValue("#VALUE!");
    const cond = this.scalar(args[0]);
    if (isErrorValue(cond)) return cond;
    const bit = excelLogical(cond);
    if (isErrorValue(bit)) return bit;
    const branch = bit ? args[1] : args[2];
    if (!branch) return false;
    return this.scalar(branch) ?? 0;
  }

  private callIfs(args: Ast[]): FormulaValue {
    if (args.length < 2) return errorValue("#N/A");
    for (let i = 0; i + 1 < args.length; i += 2) {
      const cond = this.scalar(args[i]);
      if (isErrorValue(cond)) return cond;
      const bit = excelLogical(cond);
      if (isErrorValue(bit)) return bit;
      if (bit) return this.scalar(args[i + 1]);
    }
    return errorValue("#N/A");
  }

  private callIfError(args: Ast[]): FormulaValue {
    if (!args.length) return errorValue("#VALUE!");
    const value = this.scalar(args[0]);
    if (!isErrorValue(value)) return value;
    return args[1] !== undefined ? this.scalar(args[1]) : 0;
  }

  private callIfNa(args: Ast[]): FormulaValue {
    if (!args.length) return errorValue("#VALUE!");
    const value = this.scalar(args[0]);
    if (isErrorValue(value) && value.error === "#N/A") {
      return args[1] !== undefined ? this.scalar(args[1]) : 0;
    }
    return value;
  }

  private callAnd(args: Ast[]): FormulaValue {
    return this.callLogical(args, true);
  }

  private callOr(args: Ast[]): FormulaValue {
    return this.callLogical(args, false);
  }

  private callLogical(args: Ast[], and: boolean): FormulaValue {
    let count = 0;
    let result = and;
    for (const arg of args) {
      const reference = arg.kind === "ref" || arg.kind === "range";
      for (const item of this.argValues(arg)) {
        if (isErrorValue(item)) return item;
        if (reference && (item === null || typeof item === "string")) continue;
        const bit = excelLogical(item);
        if (isErrorValue(bit)) return bit;
        count += 1;
        result = and ? result && bit : result || bit;
      }
    }
    return count ? result : errorValue("#VALUE!");
  }

  private callSwitch(args: Ast[]): FormulaValue {
    if (args.length < 3) return errorValue("#N/A");
    const expr = this.scalar(args[0]);
    if (isErrorValue(expr)) return expr;
    for (let i = 1; i + 1 < args.length; i += 2) {
      const candidate = this.scalar(args[i]);
      if (isErrorValue(candidate)) return candidate;
      if (compareLookup(expr, candidate) === 0) return this.scalar(args[i + 1]);
    }
    if (args.length % 2 === 0) return this.scalar(args[args.length - 1]);
    return errorValue("#N/A");
  }

  private callChoose(args: Ast[]): FormulaValue {
    if (args.length < 2) return errorValue("#VALUE!");
    const index = Math.trunc(toNumber(this.scalar(args[0])) ?? 0);
    if (index < 1 || index >= args.length) return errorValue("#VALUE!");
    return this.scalar(args[index]);
  }

  private callSumIf(args: Ast[]): FormulaValue {
    return this.callSingleCriteria(args, false);
  }

  private callMultiCriteria(name: "SUMIFS" | "COUNTIFS" | "AVERAGEIFS", args: Ast[]): FormulaValue {
    const firstCriteria = name === "COUNTIFS" ? 0 : 1;
    if (args.length < firstCriteria + 2 || (args.length - firstCriteria) % 2 !== 0) return errorValue("#VALUE!");
    const result = firstCriteria ? this.argMatrix(args[0]) : undefined;
    const checks: Array<{ matrix: FormulaValue[][]; criterion: FormulaValue }> = [];
    const first = result ?? this.argMatrix(args[0]);
    const rows = first.length;
    const columns = first[0]?.length ?? 0;
    for (let i = firstCriteria; i < args.length; i += 2) {
      const matrix = i === 0 ? first : this.argMatrix(args[i]);
      const criterion = this.scalar(args[i + 1]);
      if (isErrorValue(criterion)) return criterion;
      if (matrix.length !== rows || matrix[0]?.length !== columns) return errorValue("#VALUE!");
      checks.push({ matrix, criterion: criterion ?? 0 });
    }
    let total = 0;
    let count = 0;
    for (let ri = 0; ri < rows; ri += 1) {
      for (let ci = 0; ci < columns; ci += 1) {
        if (!checks.every(({ matrix, criterion }) => matchCriteria(matrix[ri][ci], criterion))) continue;
        if (!result) {
          count += 1;
          continue;
        }
        const value = result[ri][ci];
        if (isErrorValue(value)) return value;
        if (typeof value === "number") {
          total += value;
          count += 1;
        } else if (typeof value === "boolean") {
          total += Number(value);
          count += 1;
        }
      }
    }
    if (name === "COUNTIFS") return count;
    if (name === "SUMIFS") return total;
    return count ? total / count : errorValue("#DIV/0!");
  }

  private callCountIf(args: Ast[]): FormulaValue {
    if (args.length < 2) return errorValue("#VALUE!");
    const range = this.argValues(args[0]);
    const criteria = this.scalar(args[1]) ?? 0;
    if (isErrorValue(criteria)) return criteria;
    return range.filter((item) => matchCriteria(item, criteria)).length;
  }

  private callAverageIf(args: Ast[]): FormulaValue {
    return this.callSingleCriteria(args, true);
  }

  private callSingleCriteria(args: Ast[], average: boolean): FormulaValue {
    if (args.length < 2 || args.length > 3) return errorValue("#VALUE!");
    const range = this.argMatrix(args[0]);
    const criteria = this.scalar(args[1]) ?? 0;
    if (isErrorValue(criteria)) return criteria;
    const result = args[2] && args[2].kind !== "missing"
      ? this.resultMatrix(args[2], range.length, range[0]?.length ?? 0)
      : range;
    let total = 0;
    let count = 0;
    for (let ri = 0; ri < range.length; ri += 1) {
      for (let ci = 0; ci < range[ri].length; ci += 1) {
        if (!matchCriteria(range[ri][ci], criteria)) continue;
        const value = result[ri]?.[ci];
        if (value === undefined) continue;
        if (isErrorValue(value)) return value;
        if (typeof value !== "number") continue;
        total += value;
        count += 1;
      }
    }
    return average ? count ? total / count : errorValue("#DIV/0!") : total;
  }

  private resultMatrix(arg: Ast, rows: number, columns: number): FormulaValue[][] {
    if (arg.kind !== "ref" && arg.kind !== "range") return this.argMatrix(arg);
    const evaluator = this.evaluatorFor(arg.sheet);
    if (!(evaluator instanceof Evaluator)) return [[evaluator]];
    const start = arg.kind === "ref" ? arg.value : arg.start;
    const columnRange = isColumnRef(start);
    const [ci, ri] = columnRange ? [indexAt(start), 0] : expr2xy(start);
    return this.fillMatrix(evaluator, ri, ri + rows - 1, ci, ci + columns - 1);
  }

  private callIndex(args: Ast[]): FormulaValue {
    if (args.length < 2) return errorValue("#VALUE!");
    const grid = this.argMatrix(args[0]);
    const row = Math.trunc(toNumber(this.scalar(args[1])) ?? 0);
    const colArg = args[2] !== undefined ? Math.trunc(toNumber(this.scalar(args[2])) ?? 0) : 0;
    const rows = grid.length;
    const cols = grid[0]?.length ?? 0;
    let ri = row;
    let ci = colArg;
    if (cols === 1 && args[2] === undefined) {
      ci = 1;
    } else if (rows === 1 && args[2] === undefined) {
      ci = row;
      ri = 1;
    }
    if (ri < 1 || ci < 1 || ri > rows || ci > cols) return errorValue("#REF!");
    return grid[ri - 1]?.[ci - 1] ?? 0;
  }

  private callMatch(args: Ast[]): FormulaValue {
    if (args.length < 2) return errorValue("#N/A");
    const lookup = this.scalar(args[0]);
    if (isErrorValue(lookup)) return lookup;
    const vector = this.argValues(args[1]);
    const type = args[2] !== undefined ? (toNumber(this.scalar(args[2])) ?? 1) : 1;
    if (type === 0) {
      const index = vector.findIndex((item) => exactLookup(item, lookup));
      return index < 0 ? errorValue("#N/A") : index + 1;
    }
    let found = -1;
    if (type > 0) {
      for (let i = 0; i < vector.length; i += 1) {
        if (compareLookup(vector[i], lookup) <= 0) found = i;
        else break;
      }
    } else {
      for (let i = 0; i < vector.length; i += 1) {
        if (compareLookup(vector[i], lookup) >= 0) found = i;
        else break;
      }
    }
    return found < 0 ? errorValue("#N/A") : found + 1;
  }

  private callVlookup(args: Ast[]): FormulaValue {
    if (args.length < 3) return errorValue("#N/A");
    const lookup = this.scalar(args[0]);
    if (isErrorValue(lookup)) return lookup;
    const grid = this.argMatrix(args[1]);
    const col = Math.trunc(toNumber(this.scalar(args[2])) ?? 0);
    const approx = args[3] === undefined ? true : excelLogical(this.scalar(args[3]));
    if (isErrorValue(approx)) return approx;
    if (col < 1 || !grid[0] || col > grid[0].length) return errorValue("#REF!");
    if (!approx) {
      const row = grid.find((item) => exactLookup(item[0], lookup));
      return row ? (row[col - 1] ?? 0) : errorValue("#N/A");
    }
    let found: FormulaValue[] | undefined;
    for (const row of grid) {
      if (compareLookup(row[0], lookup) <= 0) found = row;
      else break;
    }
    return found ? (found[col - 1] ?? 0) : errorValue("#N/A");
  }

  private callXlookup(args: Ast[]): FormulaValue {
    if (args.length < 3 || args.length > 6) return errorValue("#VALUE!");
    const lookup = this.scalar(args[0]);
    if (isErrorValue(lookup)) return lookup;
    const keys = this.argMatrix(args[1]);
    const values = this.argMatrix(args[2]);
    const rows = keys.length;
    const columns = keys[0]?.length ?? 0;
    if ((rows > 1 && columns > 1) || rows !== values.length || columns !== values[0]?.length) return errorValue("#VALUE!");
    const mode = args[4] === undefined || args[4].kind === "missing" ? 0 : this.scalar(args[4]);
    const search = args[5] === undefined || args[5].kind === "missing" ? 1 : this.scalar(args[5]);
    if (isErrorValue(mode)) return mode;
    if (isErrorValue(search)) return search;
    const matchMode = asNumber(mode);
    const searchMode = asNumber(search);
    if (matchMode === null || ![-1, 0, 1, 2].includes(matchMode) ||
      searchMode === null || ![-2, -1, 1, 2].includes(searchMode)) return errorValue("#VALUE!");
    const index = lookupIndex(keys.flat(), lookup, matchMode, searchMode);
    if (index < 0) return args[3] && args[3].kind !== "missing" ? this.scalar(args[3]) ?? 0 : errorValue("#N/A");
    return values.flat()[index] ?? 0;
  }

  private callSumProduct(args: Ast[]): FormulaValue {
    if (!args.length) return errorValue("#VALUE!");
    const matrices = args.map((arg) => this.productMatrix(arg));
    const rows = matrices[0].length;
    const columns = matrices[0][0]?.length ?? 0;
    if (matrices.some((matrix) => matrix.length !== rows || matrix[0]?.length !== columns)) return errorValue("#VALUE!");
    let total = 0;
    for (let ri = 0; ri < rows; ri += 1) {
      for (let ci = 0; ci < columns; ci += 1) {
        let product = 1;
        for (const matrix of matrices) {
          const value = matrix[ri][ci];
          if (isErrorValue(value)) return value;
          product *= typeof value === "number" ? value : 0;
        }
        total += product;
      }
    }
    return Number.isFinite(total) ? total : errorValue("#NUM!");
  }

  private productMatrix(ast: Ast): FormulaValue[][] {
    if (ast.kind === "unary") {
      return this.productMatrix(ast.expr).map((row) => row.map((value) => {
        if (isErrorValue(value)) return value;
        const number = asNumber(value);
        if (number === null) return errorValue("#VALUE!");
        return ast.op === "%" ? number / 100 : ast.op === "-" ? -number : number;
      }));
    }
    if (ast.kind !== "binary") return this.argMatrix(ast);
    const left = this.productMatrix(ast.left);
    const right = this.productMatrix(ast.right);
    const leftScalar = left.length === 1 && left[0].length === 1;
    const rightScalar = right.length === 1 && right[0].length === 1;
    if (!leftScalar && !rightScalar &&
      (left.length !== right.length || left[0]?.length !== right[0]?.length)) return [[errorValue("#VALUE!")]];
    return (leftScalar ? right : left).map((row, ri) => row.map((_, ci) => {
      const a = leftScalar ? left[0][0] : left[ri][ci];
      const b = rightScalar ? right[0][0] : right[ri][ci];
      if (isErrorValue(a)) return a;
      if (isErrorValue(b)) return b;
      return this.binary(ast.op, a, b);
    }));
  }

  private binary(
    op: Extract<Ast, { kind: "binary" }>["op"],
    left: FormulaValue,
    right: FormulaValue,
  ): FormulaValue {
    if (op === "&") {
      if (isErrorValue(left)) {
        return left;
      }
      if (isErrorValue(right)) {
        return right;
      }
      return `${excelConcatText(left)}${excelConcatText(right)}`;
    }
    if (["=", "<>", ">", ">=", "<", "<="].includes(op)) {
      const comparison = compareLookup(left ?? emptyAs(right), right ?? emptyAs(left));
      if (op === "=") return comparison === 0;
      if (op === "<>") return comparison !== 0;
      if (op === ">") {
        return comparison > 0;
      }
      if (op === ">=") {
        return comparison >= 0;
      }
      if (op === "<") {
        return comparison < 0;
      }
      return comparison <= 0;
    }
    const a = asNumber(left);
    const b = asNumber(right);
    if (a === null || b === null) {
      return errorValue("#VALUE!");
    }
    if ((op === "/" && b === 0) || (op === "^" && a === 0 && b < 0)) return errorValue("#DIV/0!");
    const value = op === "+" ? a + b : op === "-" ? a - b : op === "*" ? a * b : op === "^" ? a ** b : a / b;
    return Number.isFinite(value) ? value : errorValue("#NUM!");
  }
}

export function cellEvalKey(sheet: Sheet, ri: number, ci: number): string {
  return `${sheetId(sheet)}:${ri},${ci}`;
}

export function storeFormulaValue(cell: Cell, value: FormulaValue): void {
  cell.value = stringifyValue(value);
  cell.formulaResult = value === null ? "blank" : isErrorValue(value) ? "error"
    : typeof value === "boolean" ? "boolean" : typeof value === "string" ? "text" : undefined;
}

export function cachedFormulaValue(raw: string | number, kind?: Cell["formulaResult"]): FormulaValue {
  if (kind === "text") return String(raw);
  if (kind === "blank") return null;
  if (kind === "error") return errorValue(String(raw));
  if (typeof raw === "number") {
    return raw;
  }
  if (raw === "TRUE") {
    return true;
  }
  if (raw === "FALSE") {
    return false;
  }
  if (/^#(?:DIV\/0!|VALUE!|REF!|NAME\?|NUM!|NULL!|N\/A|CIRCLE!|SPILL!|CALC!)$/.test(raw)) {
    return errorValue(raw);
  }
  return raw;
}

function exactLookup(value: FormulaValue, lookup: FormulaValue): boolean {
  return typeof value === "string" && typeof lookup === "string"
    ? matchesWildcard(value, lookup)
    : compareLookup(value, lookup) === 0;
}

function lookupIndex(keys: FormulaValue[], lookup: FormulaValue, mode: number, search: number): number {
  const wildcard = mode === 2;
  const direction = search < 0 ? -1 : 1;
  if (Math.abs(search) === 2 && !wildcard) {
    let start = 0;
    let end = keys.length - 1;
    while (start <= end) {
      const mid = Math.floor((start + end) / 2);
      const order = compareLookup(keys[mid], lookup);
      if (order === 0) return mid;
      if (order * direction < 0) start = mid + 1;
      else end = mid - 1;
    }
    const closest = mode === direction ? start : end;
    return mode && closest >= 0 && closest < keys.length ? closest : -1;
  }
  let closest = -1;
  for (let i = direction > 0 ? 0 : keys.length - 1; i >= 0 && i < keys.length; i += direction) {
    const key = keys[i];
    if (isErrorValue(key)) continue;
    if (wildcard) {
      if (typeof key === "string" && matchesWildcard(key, String(lookup ?? ""))) return i;
      continue;
    }
    const order = compareLookup(key, lookup);
    if (order === 0) return i;
    if (Math.sign(order) === mode &&
      (closest < 0 || compareLookup(key, keys[closest]) * mode < 0)) closest = i;
  }
  return closest;
}

function emptyAs(other: FormulaValue): FormulaValue {
  if (typeof other === "boolean") return false;
  return typeof other === "string" ? "" : 0;
}

export function stringifyValue(value: FormulaValue): string | number {
  if (isErrorValue(value)) {
    return value.error;
  }
  if (value === null) {
    return "";
  }
  if (typeof value === "boolean") {
    return value ? "TRUE" : "FALSE";
  }
  return value;
}

function isColumnRef(ref: string): boolean {
  return /^[A-Z]+$/i.test(ref.trim());
}

function usedMaxRow(sheet: Sheet): number {
  let maxRow = 0;
  sheet.rows.each((ri, row) => {
    if (row.cells && Object.keys(row.cells).length > 0 && ri > maxRow) maxRow = ri;
  });
  return maxRow;
}

function findLocalSheet(tables: Sheet[], current: Sheet, name: string): Sheet | undefined {
  const key = name.trim().toLowerCase();
  return tables.find(
    (item) => item.table === current.table && item.name.trim().toLowerCase() === key,
  );
}

function excelConcatText(value: FormulaValue): string {
  if (value === null || value === "") {
    return "";
  }
  if (typeof value === "boolean") {
    return value ? "TRUE" : "FALSE";
  }
  return String(value);
}

function asNumber(value: FormulaValue): number | null {
  if (isErrorValue(value)) {
    return null;
  }
  if (typeof value === "number") {
    return value;
  }
  if (typeof value === "boolean") {
    return value ? 1 : 0;
  }
  if (value === null || value === "") {
    return 0;
  }
  const n = Number(value);
  return Number.isFinite(n) ? n : null;
}
