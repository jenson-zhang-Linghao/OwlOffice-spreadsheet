import { CellRange } from "../../model/CellRange";
import type { DataValidation } from "../../model/WorkbookMetadata";
import { MAX_XLS_COLS, biffCharacters, biffString, type BiffRecord } from "./biff";
import { decodeBiffFormula, type BiffFormulaContext } from "./biffFormula";

export const URL_MONIKER = [0xe0, 0xc9, 0xea, 0x79, 0xf9, 0xba, 0xce, 0x11, 0x8c, 0x82, 0, 0xaa, 0, 0x4b, 0xa9, 0x0b];
export const RELATIONS = ["between", "notBetween", "equal", "notEqual", "greaterThan", "lessThan", "greaterThanOrEqual", "lessThanOrEqual"];
export const VALIDATIONS = ["none", "whole", "decimal", "list", "date", "time", "textLength", "custom"];

export function biffRange(view: DataView, offset: number): CellRange {
  const range = new CellRange(view.getUint16(offset, true), view.getUint16(offset + 4, true),
    view.getUint16(offset + 2, true), view.getUint16(offset + 6, true));
  if (range.eci >= MAX_XLS_COLS) throw new RangeError("BIFF range column");
  return range;
}

export function readValidation({ bytes, view }: BiffRecord, context: BiffFormulaContext): DataValidation | undefined {
  const flags = view.getUint32(0, true);
  const type = VALIDATIONS[flags & 15];
  if (!type) return;
  let pos = 4;
  const readText = (): string => {
    const value = biffString(bytes, pos + 2, view.getUint16(pos, true));
    pos = value.end;
    return value.text.replaceAll("\0", "");
  };
  const promptTitle = readText(), errorTitle = readText(), prompt = readText(), error = readText();
  const readTokens = (): Uint8Array => {
    const size = view.getUint16(pos, true);
    const start = pos + 4;
    pos = start + size;
    if (pos > bytes.length) throw new RangeError("BIFF validation formula");
    return bytes.subarray(start, pos);
  };
  const tokens1 = readTokens(), tokens2 = readTokens();
  const count = view.getUint16(pos, true);
  if (!count || pos + 2 + count * 8 > bytes.length) throw new RangeError("BIFF validation ranges");
  const ranges = Array.from({ length: count }, (_, i) => biffRange(view, pos + 2 + i * 8));
  const anchor = { ri: ranges[0].sri, ci: ranges[0].sci };
  let formula1 = tokens1.length ? decodeBiffFormula(tokens1, anchor, context) : undefined;
  const formula2 = type !== "list" && tokens2.length ? decodeBiffFormula(tokens2, anchor, context) : undefined;
  if (type === "list" && flags & 0x80) {
    if (tokens1[0] !== 0x17) return;
    const terms = biffString(tokens1, 2, tokens1[1]).text.split("\0");
    if (terms.some((term) => term.includes(","))) return;
    formula1 = `"${terms.join(",").replaceAll('"', '""')}"`;
  }
  if ((tokens1.length && !formula1) || (type !== "list" && tokens2.length && !formula2)) return;
  const attributes: Record<string, string> = {
    type, sqref: ranges.map((range) => range.toString()).join(" "),
    errorStyle: ["stop", "warning", "information"][(flags >>> 4) & 7] ?? "stop",
    allowBlank: flags & 0x100 ? "1" : "0",
    showInputMessage: flags & 0x40000 ? "1" : "0",
    showErrorMessage: flags & 0x80000 ? "1" : "0",
  };
  if (type === "list") {
    attributes.showDropDown = flags & 0x200 ? "1" : "0";
  } else if (type !== "none" && type !== "custom") {
    const operator = RELATIONS[(flags >>> 20) & 15];
    if (!operator) return;
    attributes.operator = operator;
  }
  for (const [key, text] of Object.entries({ promptTitle, errorTitle, prompt, error })) {
    if (text) attributes[key] = text;
  }
  return { attributes, formula1, formula2 };
}

export function readHyperlink({ bytes, view }: BiffRecord): { range: CellRange; link: string; label?: string } | undefined {
  const range = biffRange(view, 0);
  if (range.multiple() || view.getUint32(24, true) !== 2) return;
  const flags = view.getUint32(28, true);
  let pos = 32;
  const readWide = (): string => {
    const size = view.getUint32(pos, true);
    pos += 4;
    const text = biffCharacters(bytes, pos, size, true);
    pos += size * 2;
    return text.split("\0")[0];
  };
  const label = flags & 16 ? readWide() : undefined;
  if (flags & 128) readWide(); // Target frame is a browser presentation option.
  let target = "";
  if (flags & 1) {
    if (flags & 256) target = readWide();
    else {
      if (!URL_MONIKER.every((byte, index) => bytes[pos + index] === byte)) return;
      pos += 16;
      const size = view.getUint32(pos, true);
      pos += 4;
      if (size % 2 || pos + size > bytes.length) throw new RangeError("BIFF hyperlink URL");
      target = biffCharacters(bytes, pos, size / 2, true).split("\0")[0];
      pos += size;
    }
  }
  const location = flags & 8 ? readWide() : "";
  const link = target + (location ? `#${location}` : "");
  return link ? { range, link, label } : undefined;
}

export function readHyperlinkTooltip({ bytes, view }: BiffRecord): { range: CellRange; tooltip: string } {
  const range = biffRange(view, 2);
  const tooltip = biffCharacters(bytes, 10, (bytes.length - 10) / 2, true).replace(/\0+$/, "");
  return { range, tooltip };
}
