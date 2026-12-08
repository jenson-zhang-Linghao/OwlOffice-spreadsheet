import { t } from "../i18n/locale";
import { FORMULA_ITEMS, type FormulaItem } from "./FormulaInsert";

const signatures: Record<string, string> = {
  SUM: "数值1, [数值2], …",
  AVERAGE: "数值1, [数值2], …",
  MAX: "数值1, [数值2], …",
  MIN: "数值1, [数值2], …",
  COUNT: "值1, [值2], …",
  COUNTA: "值1, [值2], …",
  MEDIAN: "数值1, [数值2], …",
  PMT: "利率, 期数, 现值, [终值], [付款类型]",
  PV: "利率, 期数, 每期付款额, [终值], [付款类型]",
  FV: "利率, 期数, 每期付款额, [现值], [付款类型]",
  IF: "条件, 条件为真时的值, [条件为假时的值]",
  IFS: "条件1, 条件为真时的值1, [条件2], [条件为真时的值2], …",
  IFERROR: "值, 出错时的返回值",
  IFNA: "值, #N/A 时的返回值",
  AND: "条件1, [条件2], …",
  OR: "条件1, [条件2], …",
  NOT: "条件",
  XOR: "条件1, [条件2], …",
  ISBLANK: "值",
  ISERROR: "值",
  ISNA: "值",
  ISNUMBER: "值",
  ISTEXT: "值",
  SWITCH: "表达式, 匹配值1, 结果1, [匹配值2], [结果2], …",
  CHOOSE: "序号, 值1, [值2], …",
  SUMIF: "条件区域, 条件, [求和区域]",
  SUMIFS: "求和区域, 条件区域1, 条件1, [条件区域2], [条件2], …",
  COUNTIF: "条件区域, 条件",
  COUNTIFS: "条件区域1, 条件1, [条件区域2], [条件2], …",
  AVERAGEIF: "条件区域, 条件, [平均值区域]",
  AVERAGEIFS: "平均值区域, 条件区域1, 条件1, [条件区域2], [条件2], …",
  INDEX: "区域, 行号, [列号]",
  MATCH: "查找值, 查找区域, [匹配类型]",
  VLOOKUP: "查找值, 数据区域, 返回列号, [近似匹配]",
  XLOOKUP: "查找值, 查找区域, 返回区域, [找不到时的值], [匹配模式], [搜索模式]",
  UNIQUE: "数组, [按列比较], [仅出现一次]",
  SEQUENCE: "行数, [列数], [起始值], [步长]",
  ROUND: "数值, 位数",
  ROUNDUP: "数值, 位数",
  ROUNDDOWN: "数值, 位数",
  ABS: "数值",
  INT: "数值",
  MOD: "被除数, 除数",
  POWER: "底数, 指数",
  SQRT: "数值",
  PRODUCT: "数值1, [数值2], …",
  SUMPRODUCT: "数组1, [数组2], …",
  CONCAT: "文本1, [文本2], …",
  LEFT: "文本, [字符数]",
  RIGHT: "文本, [字符数]",
  MID: "文本, 起始位置, 字符数",
  LEN: "文本",
  TRIM: "文本",
  SUBSTITUTE: "文本, 原文本, 新文本, [替换第几次出现]",
  TEXT: "值, 格式",
  TEXTJOIN: "分隔符, 忽略空白, 文本1, [文本2], …",
  UPPER: "文本",
  LOWER: "文本",
  EXACT: "文本1, 文本2",
  DATE: "年, 月, 日",
  TODAY: "",
  YEAR: "日期",
  MONTH: "日期",
  DAY: "日期",
};

type Call = { name: string; argument: number };
const operand = /[=+\-*/^&<>,:(;]/;
const nameEnd = /[A-Za-z_][A-Za-z0-9_.]*$/;

function context(text: string, cursor: number): { quoted: boolean; call?: Call } {
  const stack: Call[] = [];
  let quote = "";
  for (let i = 0; i < cursor; i += 1) {
    const char = text[i];
    if (quote) {
      if (char === quote) {
        if (text[i + 1] === quote && i + 1 < cursor) i += 1;
        else quote = "";
      }
    } else if (char === '"' || char === "'") {
      quote = char;
    } else if (char === "(" || char === "{") {
      const name = char === "(" ? nameEnd.exec(text.slice(0, i).trimEnd())?.[0].toUpperCase() ?? "" : "";
      stack.push({ name, argument: 0 });
    } else if (char === ")" || char === "}") {
      stack.pop();
    } else if ((char === "," || char === ";") && stack.length) {
      stack[stack.length - 1].argument += 1;
    }
  }
  return { quoted: !!quote, call: stack.reverse().find(({ name }) => Object.hasOwn(signatures, name)) };
}

function startsOperand(text: string, cursor: number): boolean {
  const prefix = text.slice(0, cursor).trimEnd();
  const preceding = prefix.at(-1);
  return !!preceding && operand.test(preceding) && !context(text, cursor).quoted;
}

export function canInsertFormulaReference(text: string, cursor: number): boolean {
  const following = text.slice(cursor).trimStart()[0];
  return (!following || following === ")" || operand.test(following)) && startsOperand(text, cursor);
}

export function formulaSuggestions(text: string, cursor: number): { items: FormulaItem[]; start: number; end: number } | undefined {
  if (!text.trimStart().startsWith("=")) return undefined;
  const match = nameEnd.exec(text.slice(0, cursor));
  if (!match || !startsOperand(text, match.index)) return undefined;
  const prefix = match[0].toUpperCase();
  const end = cursor + (text.slice(cursor).match(/^[A-Za-z0-9_.]*/)?.[0].length ?? 0);
  if (text[end] === "!" || text[end] === ":") return undefined;
  const items = FORMULA_ITEMS.filter(({ name }) => name.startsWith(prefix));
  items.sort((a, b) => a.name.length - b.name.length || a.name.localeCompare(b.name));
  return items.length ? { items, start: match.index, end } : undefined;
}

export function formulaArgumentHint(text: string, cursor: number): { name: string; args: string[]; active: number } | undefined {
  if (!text.trimStart().startsWith("=")) return undefined;
  const call = context(text, cursor).call;
  if (!call) return undefined;
  const args = signatures[call.name] ? t(signatures[call.name]).split(", ") : [];
  return { name: call.name, args, active: args.at(-1) === "…" ? Math.min(call.argument, args.length - 1) : call.argument };
}
