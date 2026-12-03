import { FormulaEngine } from "../../formula/FormulaEngine";
import type { Workbook } from "../../model/Workbook";
import { XlsxReader } from "./XlsxReader";

export async function prepareXlsxWorkbook(input: Blob | ArrayBuffer, signal?: AbortSignal): Promise<Workbook> {
  const bytes = input instanceof ArrayBuffer ? input : await input.arrayBuffer();
  signal?.throwIfAborted();
  const book = await new XlsxReader().read(bytes);
  signal?.throwIfAborted();
  const engine = new FormulaEngine();
  engine.attach(book);
  engine.recalculateValues(book.active());
  for (const sheet of book.sheets) sheet.refreshFilterView();
  return book;
}
