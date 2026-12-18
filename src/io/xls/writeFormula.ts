import type { Ast } from "../../formula/Ast";
import { Lexer } from "../../formula/Lexer";
import { Parser } from "../../formula/Parser";
import { t } from "../../i18n/locale";
import type { Workbook } from "../../model/Workbook";
import { expr2xy } from "../../shared/alphabet";
import { BIFF_ERRORS, MAX_XLS_ROWS } from "./biff";
import { BINARY_OPERATORS, CACHED_FUNCTIONS, FUNCTIONS } from "./biffFormula";
import { BiffWriter, checkPosition } from "./BiffWriter";

const functions = { ...FUNCTIONS, ...CACHED_FUNCTIONS };
const ids = new Map(Object.entries(functions).map(([key, [name]]) => [name, Number(key)]));
ids.set("CONCATENATE", 336);

export function errorCode(value: string) {
  const code = Object.keys(BIFF_ERRORS).find(key => BIFF_ERRORS[Number(key)] === value);
  if (code === undefined) throw new Error(t("XLS 不支持错误值 {0}。", value));
  return Number(code);
}

function position(ref: string, anchor?: [number, number]) {
  const [ci, ri] = expr2xy(ref);
  checkPosition(ri, ci);
  const relCol = !ref.startsWith("$"), relRow = !/\$\d+$/.test(ref);
  const row = ri - (anchor && relRow ? anchor[0] : 0);
  const col = ci - (anchor && relCol ? anchor[1] : 0);
  return { row, col: (col & 255) | (relCol ? 0x4000 : 0) | (relRow ? 0x8000 : 0) };
}

// BIFF stores a postfix program, with sheet and defined-name indices in the globals stream.
export function writeFormula(book: Workbook, sheet: string | undefined, formula: string, label: string,
  reference = false, anchor?: [number, number], importedCache = false): Uint8Array {
  const out = new BiffWriter();
  function emit(ast: Ast, asRef = false): void {
    const cls = asRef ? 0 : 0x20;
    switch (ast.kind) {
      case "missing": out.byte(0x16); return;
      case "number":
        if (!Number.isFinite(ast.value)) throw new RangeError();
        if (Number.isInteger(ast.value) && ast.value >= 0 && ast.value <= 65535) out.byte(0x1e).word(ast.value);
        else out.byte(0x1f).double(ast.value);
        return;
      case "string": out.byte(0x17).string(ast.value, true); return;
      case "error": out.byte(0x1c).byte(errorCode(ast.value)); return;
      case "binary":
        emit(ast.left);
        emit(ast.right);
        out.byte(3 + BINARY_OPERATORS.indexOf(ast.op));
        return;
      case "unary":
        emit(ast.expr);
        out.byte(ast.op === "+" ? 0x12 : ast.op === "-" ? 0x13 : 0x14);
        return;
      case "name": {
        const scope = (ast.sheet ?? sheet)?.toUpperCase();
        const matches = (name: string) => name.toUpperCase() === ast.value.toUpperCase();
        let index = book.definedNames.findIndex(n => matches(n.name) && n.scope?.toUpperCase() === scope);
        if (index < 0 && !ast.sheet) index = book.definedNames.findIndex(n => matches(n.name) && !n.scope);
        if (index < 0) throw new RangeError();
        out.byte(0x23 + cls).dword(index + 1);
        return;
      }
      case "ref": case "range": {
        const range = ast.kind === "range";
        const first = range ? ast.start : ast.value;
        const whole = /^[A-Z]+$/i.test(first);
        const start = position(whole ? first + "$1" : first, anchor);
        const end = range ? position(whole ? ast.end + "$" + MAX_XLS_ROWS : ast.end, anchor) : undefined;
        if (ast.sheet) {
          const index = book.sheets.findIndex(s => s.name.toUpperCase() === ast.sheet!.toUpperCase());
          if (index < 0 || anchor) throw new RangeError();
          out.byte((range ? 0x3b : 0x3a) + cls).word(index);
        } else {
          const relative = anchor && ((start.col | (end?.col ?? 0)) & 0xc000);
          out.byte((range ? 0x25 : 0x24) + cls + (relative ? 8 : 0));
        }
        out.word(start.row);
        if (end) out.word(end.row);
        out.word(start.col);
        if (end) out.word(end.col);
        return;
      }
      case "call": {
        const id = ids.get(ast.name);
        const count = ast.args.length;
        if (id === undefined || count > 30 || (!importedCache && CACHED_FUNCTIONS[id])) throw new RangeError();
        const arity = functions[id][1];
        if (arity !== undefined && count !== arity) throw new RangeError();
        const aggregate = ["SUM","AVERAGE","MAX","MIN","COUNT","COUNTA","PRODUCT","MEDIAN","AND","OR","STDEV","STDEVP","VAR","VARP","COUNTBLANK"].includes(ast.name);
        ast.args.forEach((arg, i) => emit(arg, aggregate || arg.kind === "range"
          || (i === 0 && ["COUNTIF","SUMIF","INDEX"].includes(ast.name)) || (i === 2 && ast.name === "SUMIF")));
        if (arity === undefined) out.byte(0x42).byte(count).word(id);
        else out.byte(0x41).word(id);
        return;
      }
      case "spill": throw new RangeError();
    }
  }
  try {
    const ast = new Parser(new Lexer(formula.replace(/^=/, "")).tokenize()).parse();
    emit(ast, reference);
    if (out.length > 1800) throw new RangeError();
    return out.data();
  } catch {
    throw new Error(t("无法将 {0} 的公式写入 XLS。请检查函数、引用范围或公式长度。", label));
  }
}
