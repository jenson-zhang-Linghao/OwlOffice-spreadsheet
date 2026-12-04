import { formulaSheetName } from "../../formula/formulaRefs";
import { stringAt } from "../../shared/alphabet";
import { binaryView } from "./CompoundFile";
import { BIFF_ERRORS, MAX_XLS_COLS, MAX_XLS_ROWS, biffString } from "./biff";

export interface BiffFormulaContext {
  /** BIFF 3D references index the ExternSheet table, including its external entries. */
  referenceSheets: readonly (string | undefined)[];
  names: readonly (string | undefined)[];
}

type Location = { ri: number; ci: number };

const BINARY_OPERATORS = ["+", "-", "*", "/", "^", "&", "<", "<=", "=", ">=", ">", "<>"] as const;

// BIFF Ftab IDs for functions that the sheet's evaluator already calculates.
const FUNCTIONS: Record<number, readonly [string, number?]> = {
  0: ["COUNT"], 1: ["IF"], 2: ["ISNA", 1], 3: ["ISERROR", 1],
  4: ["SUM"], 5: ["AVERAGE"], 6: ["MIN"], 7: ["MAX"],
  20: ["SQRT", 1], 24: ["ABS", 1], 25: ["INT", 1], 27: ["ROUND", 2],
  31: ["MID", 3], 32: ["LEN", 1], 34: ["TRUE", 0], 35: ["FALSE", 0],
  36: ["AND"], 37: ["OR"], 38: ["NOT", 1], 39: ["MOD", 2],
  56: ["PV"], 57: ["FV"], 59: ["PMT"], 64: ["MATCH"], 65: ["DATE", 3],
  67: ["DAY", 1], 68: ["MONTH", 1], 69: ["YEAR", 1],
  100: ["CHOOSE"], 102: ["VLOOKUP"], 29: ["INDEX"],
  112: ["LOWER", 1], 113: ["UPPER", 1], 115: ["LEFT"], 116: ["RIGHT"],
  117: ["EXACT", 2], 118: ["TRIM", 1], 120: ["SUBSTITUTE"], 127: ["ISTEXT", 1],
  128: ["ISNUMBER", 1], 129: ["ISBLANK", 1], 169: ["COUNTA"],
  183: ["PRODUCT"], 212: ["ROUNDUP", 2], 213: ["ROUNDDOWN", 2],
  221: ["TODAY", 0], 227: ["MEDIAN"], 228: ["SUMPRODUCT"],
  337: ["POWER", 2], 336: ["CONCAT"], 345: ["SUMIF"], 346: ["COUNTIF"],
};

/** Converts supported BIFF8 reverse-Polish tokens to ordinary editable A1 formula text. */
export function decodeBiffFormula(bytes: Uint8Array, at: Location, context: BiffFormulaContext): string | undefined {
  try {
    return decode(bytes, at, context);
  } catch (error) {
    if (!(error instanceof RangeError)) throw error;
    return undefined;
  }
}

function decode(bytes: Uint8Array, at: Location, context: BiffFormulaContext): string | undefined {
  const view = binaryView(bytes);
  const stack: string[] = [];
  let pos = 0;
  function pop(): string {
    const item = stack.pop();
    if (item === undefined) throw new RangeError("BIFF formula stack");
    return item;
  }
  const byte = (): number => view.getUint8(pos++);
  const word = (): number => { const value = view.getUint16(pos, true); pos += 2; return value; };
  function field(relative: boolean, range: boolean): string {
    const firstRow = word();
    const lastRow = range ? word() : firstRow;
    const firstCol = word();
    if (!range) return reference(firstRow, firstCol, at, relative);
    const lastCol = word();
    const first = reference(firstRow, firstCol, at, relative);
    const last = reference(lastRow, lastCol, at, relative);
    return first === "#REF!" || last === "#REF!" ? "#REF!" : `${first}:${last}`;
  }
  function call(id: number, count?: number): boolean {
    const fn = FUNCTIONS[id];
    const args = count ?? fn?.[1];
    if (!fn || args === undefined || args > stack.length) return false;
    stack.push(`${fn[0]}(${stack.splice(stack.length - args, args).join(",")})`);
    return true;
  }

  while (pos < bytes.length) {
    const raw = byte();
    const token = raw >= 0x20 ? (raw & 0x1f) | 0x20 : raw;
    if (token >= 0x03 && token <= 0x0e) {
      const right = pop();
      stack.push(`(${pop()}${BINARY_OPERATORS[token - 3]}${right})`);
      continue;
    }
    switch (token) {
      case 0x12: stack.push(`(+${pop()})`); break;
      case 0x13: stack.push(`(-${pop()})`); break;
      case 0x14: stack.push(`(${pop()}%)`); break;
      case 0x15: if (!stack.length) return; break;
      case 0x16: stack.push(""); break;
      case 0x17: {
        const size = byte();
        const value = biffString(bytes, pos, size);
        pos = value.end;
        stack.push(`"${value.text.replaceAll('"', '""')}"`);
        break;
      }
      case 0x19: {
        const kind = byte();
        const offset = word();
        if (kind === 0x04) pos += (offset + 1) * 2;
        if (kind === 0x10) stack.push(`SUM(${pop()})`);
        if (![0x01, 0x02, 0x04, 0x08, 0x10, 0x40, 0x41].includes(kind)) return;
        break;
      }
      case 0x1c: {
        const error = BIFF_ERRORS[byte()];
        if (!error || error === "#GETTING_DATA") return;
        stack.push(error);
        break;
      }
      case 0x1d: stack.push(byte() ? "TRUE" : "FALSE"); break;
      case 0x1e: stack.push(String(word())); break;
      case 0x1f: {
        const number = view.getFloat64(pos, true);
        if (!Number.isFinite(number)) return;
        stack.push(String(number));
        pos += 8;
        break;
      }
      case 0x21: if (!call(word())) return; break;
      case 0x22: {
        const args = byte() & 127;
        if (!call(word(), args)) return;
        break;
      }
      case 0x23: {
        const index = view.getUint32(pos, true);
        pos += 4;
        const name = context.names[index - 1];
        if (!name) return;
        stack.push(name);
        break;
      }
      case 0x24: case 0x25: stack.push(field(false, token === 0x25)); break;
      case 0x26: case 0x27: case 0x28: pos += 6; break;
      case 0x29: pos += 2; break;
      case 0x2a: case 0x2b: pos += token === 0x2a ? 4 : 8; stack.push("#REF!"); break;
      case 0x2c: case 0x2d: stack.push(field(true, token === 0x2d)); break;
      case 0x3a: case 0x3b: {
        const sheet = context.referenceSheets[word()];
        if (!sheet) return;
        const ref = field(false, token === 0x3b);
        stack.push(ref === "#REF!" ? ref : `${formulaSheetName(sheet)}!${ref}`);
        break;
      }
      case 0x3c: case 0x3d: pos += token === 0x3c ? 6 : 10; stack.push("#REF!"); break;
      default: return;
    }
  }
  const result = stack[0];
  if (pos !== bytes.length || stack.length !== 1 || !result) return;
  return result.startsWith("(") && result.endsWith(")") ? result.slice(1, -1) : result;
}

function reference(row: number, encodedCol: number, at: Location, offsets: boolean): string {
  const colRelative = Boolean(encodedCol & 0x4000);
  const rowRelative = Boolean(encodedCol & 0x8000);
  let col = encodedCol & 0xff;
  if (offsets && colRelative) col = (at.ci + col) & 0xff;
  if (offsets && rowRelative) row = (at.ri + row) & 0xffff;
  if (col >= MAX_XLS_COLS || row >= MAX_XLS_ROWS) return "#REF!";
  return `${colRelative ? "" : "$"}${stringAt(col)}${rowRelative ? "" : "$"}${row + 1}`;
}
