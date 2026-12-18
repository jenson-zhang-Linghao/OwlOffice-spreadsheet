import { t } from "../../i18n/locale";
import type { Cell } from "../../model/Cell";
import { Workbook, validateSheetName } from "../../model/Workbook";
import { DEFAULT_ROW_HEIGHT } from "../../shared/constants";

const MAX_ROWS = 1048576;
const MAX_COLS = 16384;
const TEXT_STYLE = 0;
const MULTILINE_STYLE = 1;
const DECIMAL = /^[+-]?((?:0|[1-9]\d*)(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i;

type Separator = "," | ";" | "\t";

export async function readCsvWorkbook(input: Blob | ArrayBuffer, signal?: AbortSignal, progress?: (fraction: number) => void): Promise<Workbook> {
  signal?.throwIfAborted();
  const bytes = input instanceof ArrayBuffer ? input : await input.arrayBuffer();
  signal?.throwIfAborted();
  const name = "name" in input && typeof input.name === "string" ? input.name : undefined;
  if (!signal) return parseCsvWorkbook(bytes, name);
  const parser = parseRows(bytes, name);
  let deadline = performance.now() + 8;
  for (;;) {
    signal.throwIfAborted();
    const step = parser.next();
    if (step.done) return step.value;
    if (performance.now() >= deadline) {
      progress?.(step.value);
      await new Promise<void>(resolve => setTimeout(resolve, 0));
      deadline = performance.now() + 8;
    }
  }
}

export function parseCsvWorkbook(bytes: ArrayBuffer, name = "Sheet1"): Workbook {
  const parser = parseRows(bytes, name);
  for (;;) {
    const step = parser.next();
    if (step.done) return step.value;
  }
}

function* parseRows(bytes: ArrayBuffer, name = "Sheet1"): Generator<number, Workbook> {
  const book = Workbook.blank(csvSheetName(name));
  const sheet = book.active();
  sheet.styles = [{ numFmt: "@" }, { numFmt: "@", textwrap: true }];
  const text = decodeCsv(bytes);
  const directive = /^sep=([,;\t])(?:\r\n|\n|\r|$)/i.exec(text);
  const start = directive?.[0].length ?? 0;
  const separator = (directive?.[1] as Separator | undefined) ?? detectSeparator(text);
  if (start === text.length) return book;

  let ri = 0;
  let ci = 0;
  let pos = start;
  let fields = 0;
  for (;;) {
    if (ri >= MAX_ROWS || ci >= MAX_COLS) {
      throw new Error(t("CSV 超出 Excel 每张工作表最多 1,048,576 行、16,384 列的限制。"));
    }
    if (++fields % 2048 === 0) yield pos / text.length;
    const field = readField(text, pos, separator);
    if (!field) throw new Error(t("CSV 第 {0} 行第 {1} 列的引号格式有误。", ri + 1, ci + 1));
    if (field.value) {
      const lines = field.value.match(/\r\n|\r|\n/g)?.length ?? 0;
      const cell = csvCell(field.value, lines > 0);
      const row = sheet.rows.getOrNew(ri);
      (row.cells ??= {})[ci] = cell;
      if (lines) {
        const height = Math.min(545, (lines + 1) * DEFAULT_ROW_HEIGHT);
        if (height > sheet.rows.getHeight(ri)) sheet.rows.setHeight(ri, height);
      }
    }
    sheet.cols.len = Math.max(sheet.cols.len, ci + 1);
    sheet.rows.len = Math.max(sheet.rows.len, ri + 1);
    pos = field.end;
    if (pos >= text.length) break;
    if (text[pos] === separator) {
      ci++;
      pos++;
    } else {
      pos += text[pos] === "\r" && text[pos + 1] === "\n" ? 2 : 1;
      if (pos === text.length) break;
      ci = 0;
      ri++;
    }
  }
  return book;
}

function decodeCsv(bytes: ArrayBuffer): string {
  const prefix = new Uint8Array(bytes, 0, Math.min(bytes.byteLength, 2));
  const utf16 = prefix[0] === 0xff && prefix[1] === 0xfe ? "utf-16le"
    : prefix[0] === 0xfe && prefix[1] === 0xff ? "utf-16be" : undefined;
  for (const encoding of utf16 ? [utf16] : ["utf-8", "gb18030"]) {
    try {
      const text = new TextDecoder(encoding, { fatal: true }).decode(bytes);
      if (!text.includes("\0")) return text;
    } catch {
      // Try the next encoding if the input is malformed.
    }
  }
  throw new Error(t("无法读取 CSV 文本。请使用 UTF-8、带 BOM 的 UTF-16 或 GBK 编码。"));
}

function readField(text: string, start: number, separator: Separator): { value: string; end: number } | undefined {
  if (text[start] !== '"') {
    let end = start;
    while (end < text.length && !isFieldEnd(text[end], separator)) end++;
    return { value: text.slice(start, end), end };
  }
  const parts: string[] = [];
  let cursor = start + 1;
  while (cursor < text.length) {
    const close = text.indexOf('"', cursor);
    if (close < 0) break;
    parts.push(text.slice(cursor, close));
    if (text[close + 1] === '"') {
      parts.push('"');
      cursor = close + 2;
      continue;
    }
    let end = close + 1;
    while (text[end] === " " || (separator !== "\t" && text[end] === "\t")) end++;
    if (end === text.length || isFieldEnd(text[end], separator)) return { value: parts.join(""), end };
    break;
  }
  return undefined;
}

function isFieldEnd(char: string, separator: Separator): boolean {
  return char === separator || char === "\n" || char === "\r";
}

function detectSeparator(text: string): Separator {
  const headers = [",", ";", "\t"] as const;
  const sample: number[][] = [];
  let counts = [0, 0, 0];
  let atFieldStart = true;
  let content = false;
  for (let i = 0; i < text.length && sample.length < 8; i++) {
    const char = text[i];
    if (atFieldStart && char === '"') {
      while (++i < text.length) {
        if (text[i] !== '"') continue;
        if (text[i + 1] !== '"') break;
        i++;
      }
      atFieldStart = false;
      content = true;
    } else if (char === "\n" || char === "\r") {
      if (char === "\r" && text[i + 1] === "\n") i++;
      if (content) sample.push(counts);
      counts = [0, 0, 0];
      atFieldStart = true;
      content = false;
    } else {
      const index = headers.indexOf(char as Separator);
      atFieldStart = index >= 0;
      if (atFieldStart) counts[index]++;
      content = true;
    }
  }
  if (content && sample.length < 8) sample.push(counts);
  // Only switch away from commas if a different separator is consistent across records.
  if (sample.length >= 2 && sample[0][0] === 0) {
    for (const index of [1, 2]) {
      if (sample.every((row) => row[index] > 0 && row[index] === sample[0][index])) return headers[index];
    }
  }
  return ",";
}

function csvCell(text: string, multiline: boolean): Cell {
  const match = DECIMAL.exec(text);
  if (match) {
    const digits = match[1].replace(".", "").replace(/^0+/, "");
    const value = Number(text);
    if (digits.length <= 15 && Number.isFinite(value) && (value !== 0 || !digits)) return { text, value };
  }
  return { text, style: multiline ? MULTILINE_STYLE : TEXT_STYLE };
}

function csvSheetName(name: string): string {
  const title = name.replace(/\.csv$/i, "").replace(/[\\/:?*\[\]\u0000-\u001f]/g, "_")
    .trim().slice(0, 31).replace(/^'+|'+$/g, "").trim();
  return validateSheetName(title, [], -1) ? "Sheet1" : title;
}
