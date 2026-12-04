import type { Workbook } from "../../model/Workbook";
import { readWorkbookInWorker } from "../workbookImport";

export async function loadXlsWorkbook(file: File, signal: AbortSignal): Promise<Workbook> {
  const book = await readWorkbookInWorker(file, signal, () =>
    new Worker(new URL("./xlsImport.worker.ts", import.meta.url), { type: "module" }));
  if (book) return book;
  const { readXlsWorkbook } = await import("./readXlsWorkbook");
  return readXlsWorkbook(file, signal);
}
