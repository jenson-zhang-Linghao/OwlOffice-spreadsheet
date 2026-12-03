import type { Workbook } from "../../model/Workbook";
import { unpackXlsxWorkbook, type XlsxTransfer } from "./xlsxTransfer";
import type { XlsxImportMessage } from "./xlsxImport.worker";

export async function loadXlsxWorkbook(input: Blob | ArrayBuffer, signal: AbortSignal): Promise<Workbook> {
  signal.throwIfAborted();
  const packed = await readInWorker(input, signal);
  signal.throwIfAborted();
  if (packed) return unpackXlsxWorkbook(packed, signal);
  const { prepareXlsxWorkbook } = await import("./prepareXlsxWorkbook");
  return prepareXlsxWorkbook(input, signal);
}

function readInWorker(input: Blob | ArrayBuffer, signal: AbortSignal): Promise<XlsxTransfer | undefined> {
  return new Promise((resolve, reject) => {
    let worker: Worker;
    try {
      worker = new Worker(new URL("./xlsxImport.worker.ts", import.meta.url), { type: "module" });
    } catch {
      resolve(undefined);
      return;
    }
    const finish = (): void => {
      signal.removeEventListener("abort", abort);
      worker.terminate();
    };
    const abort = (): void => {
      finish();
      reject(signal.reason);
    };
    const fallback = (): void => {
      finish();
      resolve(undefined);
    };
    signal.addEventListener("abort", abort, { once: true });
    worker.onmessage = ({ data }: MessageEvent<XlsxImportMessage>) => {
      finish();
      if ("workbook" in data) resolve(data.workbook);
      else reject(new Error(data.error));
    };
    worker.onerror = (event) => {
      event.preventDefault();
      fallback();
    };
    worker.onmessageerror = fallback;
    try {
      worker.postMessage(input);
    } catch {
      fallback();
    }
  });
}
