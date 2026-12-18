import { readFileSync } from "node:fs";
import { afterEach, expect, it, vi } from "vitest";
import { writeXlsWorkbook } from "../../src/io/xls/XlsWriter";
import { Workbook } from "../../src/model/Workbook";
import { createSpreadsheet, type Spreadsheet, type SpreadsheetOptions } from "../../src/spreadsheet";

let editor: Spreadsheet;
const host = document.createElement("main");
const click = (selector: string) => host.querySelector<HTMLButtonElement>(selector)!.click();

function mount(options: SpreadsheetOptions = {}) {
  document.body.appendChild(host);
  const context = new Proxy({ measureText: () => ({ width: 8 }) }, {
    get: (target, key) => Reflect.get(target, key) ?? (() => {}),
  });
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  editor = createSpreadsheet(host, options);
}

afterEach(() => {
  editor?.destroy();
  host.remove();
  vi.restoreAllMocks();
});

it("keeps host read-only mode across Review, browsing and opening another workbook", async () => {
  mount({ readOnly: true, showBrowseMode: true });
  await editor.open(new File(["城市,销量"], "统计.csv"));
  click('[data-act="browse-mode"]');
  click(".ho-sheet-browse-exit");
  click('[data-ribbon-tab="review"]');
  const toggle = host.querySelector<HTMLButtonElement>('[data-act="review-read-only"]')!;
  expect(toggle.disabled).toBe(true);
  toggle.click();
  await expect(editor.exportFile()).rejects.toThrow(/只读/);
  editor.setReadOnly(false);
  expect(toggle.disabled).toBe(false);
  toggle.click();
  await expect(editor.exportFile()).rejects.toThrow(/只读/);
  toggle.click();
  expect((await editor.exportFile()).name).toBe("统计.csv");
});

it.each([{ readOnlyRecommended: "1" }, { reservationPassword: "1234" }])(
  "keeps host restrictions independent of XLS file settings %j", async settings => {
    mount();
    const book = Workbook.blank();
    Object.assign(book.fileSharing, settings);
    await editor.open(new File([writeXlsWorkbook(book)], "限制.xls"));
    await expect(editor.exportFile()).rejects.toThrow(/只读/);
    editor.setReadOnly(true);
    await editor.open(new File(["100"], "下一份.csv"));
    await expect(editor.exportFile()).rejects.toThrow(/只读/);
    editor.setReadOnly(false);
    expect((await editor.exportFile()).name).toBe("下一份.csv");
  },
);

it("cancels an in-flight export if the host switches to read-only", async () => {
  mount();
  const bytes = new Uint8Array(readFileSync("tests/fixtures/legacy-workbook.xls"));
  await editor.open(new File([bytes], "销售.xls"));
  const pending = editor.exportFile();
  editor.setReadOnly(true);
  await expect(pending).rejects.toMatchObject({ name: "AbortError" });
});

it("does not send a stale toolbar save if the warning handler locks the editor", async () => {
  const onSave = vi.fn();
  const onError = vi.fn();
  const onExportWarnings = vi.fn(() => editor.setReadOnly(true));
  mount({ onSave, onError, onExportWarnings });
  const bytes = new Uint8Array(readFileSync("tests/fixtures/legacy-workbook.xls"));
  await editor.open(new File([bytes], "筛选.xls"));
  click('[data-ribbon-tab="data"]');
  click('[data-act="data-filter"]');
  click('[data-act="save"]');
  await vi.waitFor(() => expect(onExportWarnings).toHaveBeenCalledOnce());
  expect(onSave).not.toHaveBeenCalled();
  expect(onError).not.toHaveBeenCalled();
  await expect(editor.exportFile()).rejects.toThrow(/只读/);
});

function deferred<T>() {
  let resolve!: (value: T) => void;
  const promise = new Promise<T>(done => { resolve = done; });
  return { promise, resolve };
}

const save = () => click('[data-act="save"]');
const status = () => host.querySelector('[data-save-status][role="status"]')!.textContent;

function edit(value: string) {
  const bar = host.querySelector<HTMLTextAreaElement>(".ho-sheet-fx-input")!;
  bar.focus();
  bar.value = value;
  bar.dispatchEvent(new Event("input", { bubbles: true }));
}

it("prevents overlapping uploads and sends the last requested edit after a slow save", async () => {
  const first = deferred<void>();
  const onSave = vi.fn((_file: File) => first.promise);
  mount({ onSave });
  await editor.open(new File(["原始"], "销售.csv"));
  edit("第一次");
  save();
  await vi.waitFor(() => expect(onSave).toHaveBeenCalledOnce());
  edit("第二次");
  save();
  await new Promise(resolve => setTimeout(resolve, 0));
  edit("第三次");
  save();
  await new Promise(resolve => setTimeout(resolve, 0));
  expect(onSave).toHaveBeenCalledOnce();
  first.resolve();
  await vi.waitFor(() => expect(onSave).toHaveBeenCalledTimes(2));
  expect(await Promise.all(onSave.mock.calls.map(async ([file]) => new TextDecoder().decode(await file.arrayBuffer())))).toEqual(["第一次\r\n", "第三次\r\n"]);
});

it("never exports the old file while open is pending and recovers after a failed open", async () => {
  const onSave = vi.fn();
  mount({ onSave });
  await editor.open(new File(["原始"], "old.csv"));
  const next = deferred<File>();
  const pending = editor.open(next.promise);
  save();
  await expect(editor.exportFile()).rejects.toThrow(/打开/);
  expect(onSave).not.toHaveBeenCalled();
  next.resolve(new File(["bad"], "bad.txt"));
  await expect(pending).rejects.toThrow(/xls/);
  expect((await editor.exportFile()).name).toBe("old.csv");
});

it("drops a queued save on file switch and does not block a new file", async () => {
  const first = deferred<void>();
  const onSave = vi.fn(async (_file: File) => {}).mockImplementationOnce(() => first.promise);
  mount({ onSave });
  await editor.open(new File(["原始"], "old.csv"));
  save();
  await vi.waitFor(() => expect(onSave).toHaveBeenCalledOnce());
  edit("过期");
  save();
  await new Promise(resolve => setTimeout(resolve, 0));
  await editor.open(new File(["新文件"], "other.csv"));
  save();
  await vi.waitFor(() => expect(onSave).toHaveBeenCalledTimes(2));
  first.resolve();
  await new Promise(resolve => setTimeout(resolve, 0));
  expect(onSave.mock.calls.map(([file]) => file.name)).toEqual(["old.csv", "other.csv"]);
});

it("does not report a newer edit as saved when an earlier upload finishes", async () => {
  const first = deferred<void>();
  const onSave = vi.fn(() => first.promise);
  mount({ onSave });
  await editor.open(new File(["原始"], "销售.csv"));
  save();
  await vi.waitFor(() => expect(onSave).toHaveBeenCalledOnce());
  edit("最新");
  await editor.exportFile();
  first.resolve();
  await new Promise(resolve => setTimeout(resolve, 0));
  expect(status()).toContain("未保存");
  save();
  await vi.waitFor(() => expect(status()).toBe("已保存"));
  edit("再次编辑");
  await editor.exportFile();
  expect(status()).not.toBe("已保存");
});

it("rejects a mixed XLSX export if an edit is committed while the writer is running", async () => {
  mount();
  const pending = editor.exportFile();
  edit("修改");
  const latest = editor.exportFile();
  await expect(pending).rejects.toThrow(/更改/);
  expect((await latest).name).toMatch(/xlsx$/);
});

it("does not deliver the previous value when the current edit fails data validation", async () => {
  const onSave = vi.fn();
  const onError = vi.fn();
  const alert = vi.spyOn(window, "alert").mockImplementation(() => {});
  mount({ onSave, onError });
  const book = Workbook.blank();
  book.active().rows.setCellText(0, 0, "北京");
  book.active().dataValidations = [{
    attributes: { type: "list", sqref: "A1", showErrorMessage: "1" }, formula1: '"北京,上海"',
  }];
  await editor.open(new File([writeXlsWorkbook(book)], "城市.xls"));
  edit("深圳");
  save();
  await vi.waitFor(() => expect(alert).toHaveBeenCalledWith(expect.stringContaining("A1")));
  await new Promise(resolve => setTimeout(resolve, 0));
  expect(onSave).not.toHaveBeenCalled();
  expect(status()).not.toBe("已保存");
  expect(alert).toHaveBeenCalledOnce();
  edit("广州");
  await expect(editor.exportFile()).rejects.toThrow(/验证/);
  edit("上海");
  save();
  await vi.waitFor(() => expect(onSave).toHaveBeenCalledOnce());
});

it("releases the same file for retry when a host upload rejects", async () => {
  const error = new Error("offline");
  const onError = vi.fn();
  const onSave = vi.fn().mockRejectedValueOnce(error).mockResolvedValue(undefined);
  mount({ onSave, onError });
  await editor.open(new File(["数据"], "数据.csv"));
  save();
  await vi.waitFor(() => expect(onError).toHaveBeenCalledWith(error));
  expect(status()).toBe("保存失败");
  save();
  await vi.waitFor(() => expect(status()).toBe("已保存"));
  expect(onSave).toHaveBeenCalledTimes(2);
});

it("cancels stale export warnings and queued saves on destroy", async () => {
  const onExportWarnings = vi.fn();
  const first = deferred<void>();
  const onSave = vi.fn(() => first.promise);
  mount({ onSave, onExportWarnings });
  const bytes = new Uint8Array(readFileSync("tests/fixtures/legacy-workbook.xls"));
  await editor.open(new File([bytes], "数据.xls"));
  save();
  await vi.waitFor(() => expect(onSave).toHaveBeenCalledOnce());
  click('[data-ribbon-tab="data"]');
  click('[data-act="data-filter"]');
  save();
  await vi.waitFor(() => expect(status()).toContain("等待"));
  const pending = editor.exportFile();
  editor.destroy();
  first.resolve();
  await expect(pending).rejects.toMatchObject({ name: "AbortError" });
  expect(onExportWarnings).not.toHaveBeenCalled();
  expect(onSave).toHaveBeenCalledOnce();
});

it("never resumes a queued upload after the host locks and unlocks the workbook", async () => {
  const first = deferred<void>();
  const onSave = vi.fn(() => first.promise);
  mount({ onSave });
  await editor.open(new File(["初版"], "预算.csv"));
  save();
  await vi.waitFor(() => expect(onSave).toHaveBeenCalledOnce());
  edit("待保存");
  save();
  await vi.waitFor(() => expect(status()).toContain("等待"));
  editor.setReadOnly(true);
  editor.setReadOnly(false);
  first.resolve();
  await new Promise(resolve => setTimeout(resolve, 0));
  expect(onSave).toHaveBeenCalledOnce();
  save();
  await vi.waitFor(() => expect(onSave).toHaveBeenCalledTimes(2));
});

function leaving() {
  const event = new Event("beforeunload", { cancelable: true });
  window.dispatchEvent(event);
  return event.defaultPrevented;
}

it("protects pending formula-bar edits on unload and New, then clears the guard after discard", async () => {
  const confirm = vi.spyOn(window, "confirm").mockReturnValue(false);
  mount({ protectUnsavedChanges: true });
  await editor.open(new File(["原始"], "报表.csv"));
  expect(leaving()).toBe(false);
  edit("保留");
  expect(leaving()).toBe(true);
  click('[data-act="new"]');
  expect(confirm).toHaveBeenCalledWith(expect.stringContaining("报表.csv"));
  expect(await (await editor.exportFile()).text()).toContain("保留");
  expect(status()).toContain("未保存");
  expect(leaving()).toBe(true);
  confirm.mockReturnValue(true);
  click('[data-act="new"]');
  expect(status()).toBe("");
  expect(leaving()).toBe(false);
  expect((await editor.exportFile()).name).toMatch(/xlsx$/);
});

it("keeps the original and its dirty state when a pending open fails or is cancelled", async () => {
  const confirm = vi.spyOn(window, "confirm").mockReturnValue(false);
  mount({ protectUnsavedChanges: true });
  await editor.open(new File(["old"], "old.csv"));
  const next = deferred<File>();
  const pending = editor.open(next.promise);
  edit("late edit");
  next.resolve(new File(["new"], "new.csv"));
  await expect(pending).rejects.toMatchObject({ name: "AbortError" });
  expect(confirm).toHaveBeenCalledOnce();
  expect((await editor.exportFile()).name).toBe("old.csv");
  await expect(editor.open(new File(["bad"], "bad.txt"))).rejects.toThrow();
  expect(confirm).toHaveBeenCalledOnce();
  expect(status()).toContain("未保存");
  expect(await (await editor.exportFile()).text()).toContain("late edit");
  confirm.mockReturnValue(true);
  await editor.open(new File(["new"], "new.csv"));
  expect(status()).toBe("");
  expect(leaving()).toBe(false);
});

it("protects changes through failed uploads and removes the unload handler on destroy", async () => {
  const onSave = vi.fn().mockRejectedValueOnce(new Error("offline")).mockResolvedValue(undefined);
  mount({ protectUnsavedChanges: true, onSave, onError: vi.fn() });
  await editor.open(new File(["old"], "old.csv"));
  edit("changed");
  save();
  await vi.waitFor(() => expect(status()).toBe("保存失败"));
  expect(leaving()).toBe(true);
  save();
  await vi.waitFor(() => expect(status()).toBe("已保存"));
  expect(leaving()).toBe(false);
  edit("another edit");
  expect(leaving()).toBe(true);
  editor.destroy();
  expect(leaving()).toBe(false);
});

it("does not treat focus, changing tabs or browsing as unsaved edits", async () => {
  const confirm = vi.spyOn(window, "confirm").mockReturnValue(false);
  mount({ protectUnsavedChanges: true, showBrowseMode: true });
  const bytes = new Uint8Array(readFileSync("tests/fixtures/legacy-workbook.xls"));
  await editor.open(new File([bytes], "book.xls"));
  host.querySelector<HTMLTextAreaElement>(".ho-sheet-fx-input")!.focus();
  await editor.exportFile();
  click('.ho-sheet-tab[data-sheet="1"]');
  expect(leaving()).toBe(false);
  click('[data-act="browse-mode"]');
  click('.ho-sheet-tab[data-sheet="0"]');
  expect(leaving()).toBe(false);
  click(".ho-sheet-browse-exit");
  await editor.open(new File(["new"], "new.csv"));
  expect(confirm).not.toHaveBeenCalled();
});

it.each(["button", "Escape"])("cancels a pending file with %s without discarding unsaved changes", async trigger => {
  mount({ protectUnsavedChanges: true });
  await editor.open(new File(["old"], "old.csv"));
  edit("unsaved");
  await editor.exportFile();
  const source = deferred<File>();
  const pending = editor.open(source.promise);
  const panel = host.querySelector<HTMLElement>(".ho-sheet-open-progress")!;
  await vi.waitFor(() => expect(panel.hidden).toBe(false));
  if (trigger === "button") click("[data-cancel-open]");
  else host.querySelector(".ho-sheet-capture")!.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
  await expect(pending).rejects.toMatchObject({ name: "AbortError" });
  expect(panel.hidden).toBe(true);
  expect(status()).toContain("未保存");
  source.resolve(new File(["late"], "late.csv"));
  const original = await editor.exportFile();
  expect(original.name).toBe("old.csv");
  expect(await original.text()).toContain("unsaved");
});

it("supersedes a slow file immediately and ignores its eventual result", async () => {
  mount();
  const source = deferred<File>();
  const first = editor.open(source.promise);
  const stopped = expect(first).rejects.toMatchObject({ name: "AbortError" });
  await editor.open(new File(["second"], "next.csv"));
  await stopped;
  source.resolve(new File(["late"], "stale.csv"));
  expect((await editor.exportFile()).name).toBe("next.csv");
  expect(host.querySelector<HTMLElement>(".ho-sheet-open-progress")!.hidden).toBe(true);
});
