import type { Workbook } from "../../model/Workbook";
import { readWorkbookInWorker } from "../workbookImport";

export async function loadCsvWorkbook(file: File, signal: AbortSignal): Promise<Workbook> {
  const book = await readWorkbookInWorker(file, signal, () =>
    new Worker(new URL("./csvImport.worker.ts", import.meta.url), { type: "module" }));
  if (book) return book;
  const { readCsvWorkbook } = await import("./readCsvWorkbook");
  return readCsvWorkbook(file, signal);
}
