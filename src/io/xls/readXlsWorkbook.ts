import { t } from "../../i18n/locale";
import { Workbook } from "../../model/Workbook";
import type { DefinedName } from "../../model/WorkbookMetadata";
import { CompoundFile, isCompoundFile } from "./CompoundFile";
import { BIFF8, BOF, EOF, BiffStream, biffString, type BiffRecord } from "./biff";
import { decodeBiffFormula, type BiffFormulaContext } from "./biffFormula";
import { BiffStyles } from "./biffStyles";
import { readSharedStrings } from "./biffStrings";
import { applyPrintNames, printNameKind, type PrintName } from "./printLayout";
import { trackRecord } from "./saveCompatibility";
import { attachXlsCharts } from "./readChart";
import { readBiffSheet, type SheetSource } from "./readBiffSheet";

interface BiffName {
  name: string;
  tokens: Uint8Array;
  scope: number;
  hidden: boolean;
}

export async function readXlsWorkbook(input: Blob | ArrayBuffer, signal?: AbortSignal): Promise<Workbook> {
  const bytes = input instanceof ArrayBuffer ? input : await input.arrayBuffer();
  signal?.throwIfAborted();
  return parseXlsWorkbook(bytes);
}

export function parseXlsWorkbook(input: ArrayBuffer): Workbook {
  if (!isCompoundFile(input)) throw new Error(t("此文件不是 Excel 97–2003 的 .xls 工作簿。"));
  const storage = new CompoundFile(input);
  if (storage.has("EncryptedPackage")) throw new Error(t("此工作簿已加密，请先在 Excel 中解除打开密码。"));
  const bytes = storage.read("Workbook") ?? storage.read("Book");
  if (!bytes) throw new Error(t("此 .xls 文件缺少 Excel 工作簿数据流。"));
  try {
    const book = readWorkbookStream(new BiffStream(bytes));
    if (storage.hasExtraStreams()) book.importWarnings.push("其他 OLE 嵌入对象或附加数据流");
    book.xlsSource = input;
    return book;
  } catch (error) {
    if (error instanceof RangeError) throw new Error(t("此 .xls 文件不完整，或包含无效的工作簿记录。"), { cause: error });
    throw error;
  }
}

export function readWorkbookStream(stream: BiffStream): Workbook {
  const first = stream.record(0);
  if (first.id !== BOF || first.view.getUint16(0, true) !== BIFF8 || first.view.getUint16(2, true) !== 5) {
    throw new Error(t("此 .xls 版本尚不支持。请选择 Excel 97–2003（BIFF8）工作簿。"));
  }
  const book = new Workbook();
  const styles = new BiffStyles();
  const sources: SheetSource[] = [];
  const supBooks: boolean[] = [];
  const references: Array<{ book: number; first: number; last: number }> = [];
  const printNames: PrintName[] = [];
  const localNames: Array<BiffName | undefined> = [];
  const warnings = new Set<string>();
  let strings: string[] = [];
  let date1904 = false;
  let active = 0;
  let globalsEnd = 0;
  let consumed = first.end;
  for (const record of stream.records(first.end)) {
    if (record.offset < consumed) continue;
    const { id, bytes, view } = record;
    if (id === EOF) { globalsEnd = record.end; break; }
    trackRecord(book.xlsSkippedIds, id, true);
    switch (id) {
      case 0x002f: throw new Error(t("此 .xls 工作簿已加密，请先在 Excel 中解除打开密码。"));
      case 0x0085: {
        const visibility = view.getUint8(4) & 3;
        const kind = view.getUint8(5);
        const name = biffString(bytes, 7, view.getUint8(6)).text;
        const state = visibility === 2 ? "veryHidden" : visibility === 1 ? "hidden" : "visible";
        sources.push({ offset: view.getUint32(0, true), kind, name, visibility: state });
        break;
      }
      case 0x005b: {
        if (view.getUint16(0, true)) book.fileSharing.readOnlyRecommended = "1";
        const password = view.getUint16(2, true);
        if (password) {
          book.fileSharing.reservationPassword = password.toString(16).toUpperCase().padStart(4, "0");
          const size = view.getUint16(4, true);
          book.fileSharing.userName = size ? biffString(bytes, 6, size).text : "";
        }
        break;
      }
      case 0x0022: date1904 = view.getUint16(0, true) === 1; break;
      case 0x003d: active = view.getUint16(10, true); break;
      case 0x00fc: {
        const parts = stream.continued(record);
        strings = readSharedStrings(parts);
        consumed = parts.at(-1)!.end;
        break;
      }
      case 0x01ae: supBooks.push(view.getUint16(2, true) === 0x0401); break;
      case 0x0017: {
        const count = view.getUint16(0, true);
        if (2 + count * 6 > bytes.length) throw new RangeError("BIFF ExternSheet");
        for (let i = 0; i < count; i++) {
          const at = 2 + 6 * i;
          references.push({ book: view.getUint16(at, true), first: view.getUint16(at + 2, true), last: view.getUint16(at + 4, true) });
        }
        break;
      }
      case 0x0018: {
        // Formula name indices include reserved names, even when not user-editable.
        localNames.push(readName(record, printNames));
        break;
      }
      case 0x0019: if (view.getUint16(0, true)) book.protection.lockWindows = "1"; break;
      case 0x00d3: warnings.add("VBA 宏"); break;
      case 0x0012: if (view.getUint16(0, true)) book.protection.lockStructure = "1"; break;
      case 0x0013: {
        const password = view.getUint16(0, true);
        if (password) book.protection.workbookPassword = password.toString(16).toUpperCase().padStart(4, "0");
        break;
      }
      default: styles.read(record); break;
    }
  }
  if (!globalsEnd || !sources.length) throw new RangeError("BIFF workbook globals");

  const referenceSheets = references.map(({ book: owner, first: start, last }) =>
    supBooks[owner] && start === last && sources[start]?.kind === 0 ? sources[start].name : undefined);
  const names = localNames.map((entry) => entry?.name);
  const context: BiffFormulaContext = { referenceSheets, names };
  for (const [index, entry] of localNames.entries()) {
    if (!entry) continue;
    const formula = decodeBiffFormula(entry.tokens, { ri: 0, ci: 0 }, context);
    const scope = entry.scope ? sources[entry.scope - 1]?.name : undefined;
    if (!formula || (entry.scope && !scope)) {
      warnings.add("部分命名范围");
      names[index] = undefined;
    } else {
      const defined: DefinedName = { name: entry.name, formula, scope, hidden: entry.hidden ? "1" : undefined };
      book.definedNames.push(defined);
    }
  }
  for (const [index, source] of sources.entries()) {
    if (source.kind !== 0) {
      warnings.add(source.kind === 2 ? "独立图表工作表" : "宏表或对话框工作表");
      continue;
    }
    if (source.offset < globalsEnd) throw new RangeError("BIFF sheet offset");
    const sheet = readBiffSheet(stream, source, { styles, strings, date1904, formulas: context, warnings, sources, skipped: book.xlsSkippedIds });
    sheet.xlsSourceIndex = index;
    if (index === active) book.activeIndex = book.sheets.length;
    book.sheets.push(sheet);
  }
  if (!book.sheets.length) throw new Error(t("此 .xls 文件没有可打开的普通工作表。"));
  book.ensureVisibleActiveSheet();
  for (const sheet of book.sheets) sheet.styles = styles.styles.slice();
  applyPrintNames(book.sheets, printNames, referenceSheets, warnings);
  attachXlsCharts(book.sheets, warnings);
  book.importWarnings = [...warnings];
  return book;
}

function readName({ bytes, view }: BiffRecord, printNames: PrintName[]): BiffName | undefined {
  if (bytes.length < 15) throw new RangeError("BIFF name length");
  const flags = view.getUint16(0, true);
  if (flags & 0x000e) return; // Macro or function name.
  const name = biffString(bytes, 14, view.getUint8(3));
  const size = view.getUint16(4, true);
  const scope = view.getUint16(8, true);
  if (name.end + size > bytes.length) throw new RangeError("BIFF name formula");
  const tokens = bytes.subarray(name.end, name.end + size);
  const builtin = !!(flags & 0x20);
  const kind = printNameKind(name.text, builtin);
  if (kind) printNames.push({ kind, scope, tokens, builtin });
  if (kind || builtin) return;
  return { name: name.text, scope, hidden: Boolean(flags & 1), tokens };
}
