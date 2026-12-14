import type { RowData } from "../model/Rows";
import type { PreservedChart } from "../model/SheetChart";
import type { SheetJson } from "../model/SheetJson";
import { Workbook } from "../model/Workbook";
import type { FileSharing, WorkbookProtection } from "../model/WorkbookProtection";
import type { DefinedName } from "../model/WorkbookMetadata";
import type { SpillEntry } from "../model/FormulaSpills";
import { WorkbookReader } from "./json/WorkbookReader";
import { WorkbookWriter } from "./json/WorkbookWriter";

type RowEntry = [number, RowData];

export interface WorkbookTransfer {
  activeIndex: number;
  protection: WorkbookProtection;
  fileSharing: FileSharing;
  importWarnings: string[];
  definedNames: DefinedName[];
  keepEditables: boolean;
  editControlConfigured: boolean;
  enforceEditLock: boolean;
  sheets: {
    data: SheetJson;
    preservedCharts: PreservedChart[];
    hiddenRows: Uint32Array<ArrayBuffer>;
    viewRows: Uint32Array<ArrayBuffer>;
    spills: SpillEntry[];
    chunks: ArrayBuffer[];
  }[];
}

export function packWorkbook(book: Workbook): WorkbookTransfer {
  const writer = new WorkbookWriter();
  const encoder = new TextEncoder();
  return {
    activeIndex: book.activeIndex,
    protection: book.protection,
    fileSharing: book.fileSharing,
    importWarnings: book.importWarnings,
    definedNames: book.definedNames,
    keepEditables: book.keepEditables,
    editControlConfigured: book.editControlConfigured,
    enforceEditLock: book.enforceEditLock,
    sheets: book.sheets.map((sheet) => {
      const chunks: ArrayBuffer[] = [];
      let rows: string[] = [];
      let size = 0;
      const flush = (): void => {
        chunks.push(encoder.encode(`[${rows.join(",")}]`).buffer);
        rows = [];
        size = 0;
      };
      // Transfer bytes in smaller batches so the UI can yield between decoding batches.
      sheet.rows.each((ri, row) => {
        const entry = JSON.stringify([ri, row]);
        rows.push(entry);
        size += entry.length;
        if (size >= 128 * 1024) flush();
      });
      if (rows.length) flush();
      return {
        data: writer.writeSheet(sheet, false),
        preservedCharts: sheet.preservedCharts,
        hiddenRows: Uint32Array.from(sheet.autoFilter.hiddenRows),
        viewRows: Uint32Array.from(sheet.autoFilter.viewRows),
        spills: sheet.spills.entries(),
        chunks,
      };
    }),
  };
}

export async function unpackWorkbook(packed: WorkbookTransfer, signal: AbortSignal): Promise<Workbook> {
  const { sheets, ...settings } = packed;
  const book = Object.assign(new Workbook(), settings);
  const reader = new WorkbookReader();
  const decoder = new TextDecoder();
  let deadline = performance.now() + 8;
  for (const { data, chunks, hiddenRows, viewRows, spills, preservedCharts } of sheets) {
    signal.throwIfAborted();
    const sheet = reader.readSheet(data, false);
    sheet.preservedCharts = preservedCharts;
    for (const chunk of chunks) {
      const rows = JSON.parse(decoder.decode(chunk)) as RowEntry[];
      for (const [index, row] of rows) Object.assign(sheet.rows.getOrNew(index), row);
      if (performance.now() >= deadline) {
        await new Promise<void>((resolve) => setTimeout(resolve, 0));
        signal.throwIfAborted();
        deadline = performance.now() + 8;
      }
    }
    sheet.autoFilter.hiddenRows = new Set(hiddenRows);
    sheet.autoFilter.viewRows = Array.from(viewRows);
    for (const entry of spills) sheet.spills.set(entry);
    book.sheets.push(sheet);
  }
  book.ensureVisibleActiveSheet();
  return book;
}
