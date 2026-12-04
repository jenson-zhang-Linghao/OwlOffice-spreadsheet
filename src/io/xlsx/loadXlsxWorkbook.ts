import type { Workbook } from "../../model/Workbook";
import { readWorkbookInWorker } from "../workbookImport";

export async function loadXlsxWorkbook(input: Blob | ArrayBuffer, signal: AbortSignal): Promise<Workbook> {
  const book = await readWorkbookInWorker(input, signal, () =>
    new Worker(new URL("./xlsxImport.worker.ts", import.meta.url), { type: "module" }));
  signal.throwIfAborted();
  if (book) return book;
  const { prepareXlsxWorkbook } = await import("./prepareXlsxWorkbook");
  return prepareXlsxWorkbook(input, signal);
}
