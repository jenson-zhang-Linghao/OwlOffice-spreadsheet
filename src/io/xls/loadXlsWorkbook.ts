import type { Workbook } from "../../model/Workbook";
import { readWorkbookInWorker, type ImportProgress } from "../workbookImport";

export async function loadXlsWorkbook(file: File, signal: AbortSignal, progress?: ImportProgress): Promise<Workbook> {
  const book = await readWorkbookInWorker(file, signal, () =>
    new Worker(new URL("./xlsImport.worker.ts", import.meta.url), { type: "module" }), progress);
  if (book) return book;
  const { readXlsWorkbook } = await import("./readXlsWorkbook");
  return readXlsWorkbook(file, signal);
}
