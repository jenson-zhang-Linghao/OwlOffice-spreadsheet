import type { Workbook } from "../../model/Workbook";
import { readWorkbookInWorker, type ImportProgress } from "../workbookImport";

export async function loadCsvWorkbook(file: File, signal: AbortSignal, progress?: ImportProgress): Promise<Workbook> {
  // Avoid duplicating the entire cell model as JSON for ordinary CSVs.
  // Keep large whole-file text decoding off the main thread.
  if (file.size > 16 * 1024 * 1024) {
    const book = await readWorkbookInWorker(file, signal, () =>
      new Worker(new URL("./csvImport.worker.ts", import.meta.url), { type: "module" }), progress);
    if (book) return book;
  }
  const { readCsvWorkbook } = await import("./readCsvWorkbook");
  return readCsvWorkbook(file, signal, fraction => progress?.("csv", fraction));
}
