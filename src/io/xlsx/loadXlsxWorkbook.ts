import type { Workbook } from "../../model/Workbook";
import { readWorkbookInWorker, type ImportProgress } from "../workbookImport";

export async function loadXlsxWorkbook(input: Blob | ArrayBuffer, signal: AbortSignal, progress?: ImportProgress): Promise<Workbook> {
  const book = await readWorkbookInWorker(input, signal, () =>
    new Worker(new URL("./xlsxImport.worker.ts", import.meta.url), { type: "module" }), progress);
  signal.throwIfAborted();
  if (book) return book;
  const { prepareXlsxWorkbook } = await import("./prepareXlsxWorkbook");
  return prepareXlsxWorkbook(input, signal);
}
