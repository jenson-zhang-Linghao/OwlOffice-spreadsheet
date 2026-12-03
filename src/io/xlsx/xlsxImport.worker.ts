import { prepareXlsxWorkbook } from "./prepareXlsxWorkbook";
import { packXlsxWorkbook, type XlsxTransfer } from "./xlsxTransfer";

export type XlsxImportMessage = { workbook: XlsxTransfer } | { error: string };

const worker = self as unknown as {
  onmessage: (event: MessageEvent<Blob | ArrayBuffer>) => void;
  postMessage(message: XlsxImportMessage, transfer?: Transferable[]): void;
};

worker.onmessage = async ({ data }) => {
  try {
    const workbook = packXlsxWorkbook(await prepareXlsxWorkbook(data));
    const buffers = workbook.sheets.flatMap(({ chunks, hiddenRows, viewRows }) =>
      [...chunks, hiddenRows.buffer, viewRows.buffer]);
    worker.postMessage({ workbook }, buffers);
  } catch (error) {
    worker.postMessage({ error: error instanceof Error ? error.message : "打开工作簿失败。" });
  }
};
