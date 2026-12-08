import { getLocale, setLocale, t, type Locale } from "../i18n/locale";
import type { Workbook } from "../model/Workbook";
import { packWorkbook, unpackWorkbook, type WorkbookTransfer } from "./workbookTransfer";

type Input = Blob | ArrayBuffer;
type WorkerRequest = { input: Input; locale: Locale };
type WorkerResult = { workbook: WorkbookTransfer } | { error: string };

export async function readWorkbookInWorker(
  input: Input, signal: AbortSignal, createWorker: () => Worker,
): Promise<Workbook | undefined> {
  signal.throwIfAborted();
  const packed = await new Promise<WorkbookTransfer | undefined>((resolve, reject) => {
    let worker: Worker;
    try {
      worker = createWorker();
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
    worker.onmessage = ({ data }: MessageEvent<WorkerResult>) => {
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
      worker.postMessage({ input, locale: getLocale() } satisfies WorkerRequest);
    } catch {
      fallback();
    }
  });
  signal.throwIfAborted();
  return packed ? unpackWorkbook(packed, signal) : undefined;
}

export function runWorkbookImport(read: (input: Input) => Promise<Workbook>): void {
  const worker = self as unknown as {
    onmessage: (event: MessageEvent<WorkerRequest>) => void;
    postMessage(message: WorkerResult, transfer?: Transferable[]): void;
  };
  worker.onmessage = async ({ data }) => {
    setLocale(data.locale);
    try {
      const workbook = packWorkbook(await read(data.input));
      const buffers = workbook.sheets.flatMap(({ chunks, hiddenRows, viewRows }) =>
        [...chunks, hiddenRows.buffer, viewRows.buffer]);
      worker.postMessage({ workbook }, buffers);
    } catch (error) {
      worker.postMessage({ error: error instanceof Error ? error.message : t("打开工作簿失败。") });
    }
  };
}
