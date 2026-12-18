import { openCriteria, openValidation } from "../../src/ui/data/RuleDialogs";
import { prepareXlsxWorkbook } from "../../src/io/xlsx/prepareXlsxWorkbook";
import { CellRange } from "../../src/model/CellRange";
import { afterEach, beforeEach, expect, it, vi } from "vitest";
import { setLocale } from "../../src/i18n/locale";
import { Workspace } from "../../src/ui/workspace/Workspace";

const host = document.createElement("main");
let ws: Workspace;

beforeEach(() => {
  document.body.append(host);
  const context = new Proxy({ measureText: () => ({ width: 8 }) }, {
    get: (target, key) => Reflect.get(target, key) ?? (() => {}),
  });
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  ws = new Workspace(host);
  const sheet = ws.sheet();
  [["城市", "收入"], ["北京", "1"], ["南京", "2"], ["上海", "3"], ["北京", "4"], ["", "5"]]
    .forEach((row, ri) => row.forEach((value, ci) => sheet.rows.setCellText(ri, ci, value)));
  sheet.autoFilter.ref = "A1:B6";
  sheet.refreshFilterView();
});

afterEach(() => {
  document.querySelectorAll("dialog.ho-sheet-data-dialog").forEach(dialog => dialog.remove());
  ws.destroy();
  host.remove();
  setLocale("zh-CN");
  vi.restoreAllMocks();
});

const menu = () => document.querySelector<HTMLElement>(".ho-sheet-sort-filter");
const button = (name: string) => menu()!.querySelector<HTMLButtonElement>('[data-act="' + name + '"]')!;
const search = () => menu()!.querySelector<HTMLInputElement>('input[type="search"]')!;
const choices = () => [...menu()!.querySelectorAll<HTMLButtonElement>(".ho-sheet-filter-body [data-value]")];
function input(value: string) {
  search().value = value;
  search().dispatchEvent(new Event("input", { bubbles: true }));
}
function key(target: HTMLElement, key: string, options: KeyboardEventInit = {}) {
  target.dispatchEvent(new KeyboardEvent("keydown", { bubbles: true, cancelable: true, key, ...options }));
}

it("opens from the header, accepts the search on Enter, and supports undo and redo", () => {
  const filter = ws.sheet().autoFilter;
  key(ws.capture, "ArrowDown", { altKey: true });
  expect(document.activeElement).toBe(search());
  input("京");
  expect(choices().map(item => item.dataset.value).sort()).toEqual(["北京", "南京"]);
  key(search(), "Enter", { isComposing: true });
  expect(menu()).not.toBeNull();
  key(search(), "Enter");
  expect(menu()).toBeNull();
  expect([...filter.hiddenRows]).toEqual([3, 5]);
  expect(ws.history.undo()).toBe(true);
  expect(filter.hiddenRows.size).toBe(0);
  expect(ws.history.redo()).toBe(true);
  expect([...filter.hiddenRows]).toEqual([3, 5]);
});

it("rejects empty selections and restores pending checks after clearing the search", () => {
  ws.openFilterMenu(0);
  choices().find(item => item.dataset.value === "上海")!.click();
  input("京");
  button("clear-all").click();
  expect(button("ok").disabled).toBe(true);
  button("select-all").click();
  expect(button("ok").disabled).toBe(false);
  input("不存在");
  expect(choices()).toHaveLength(0);
  key(search(), "Enter");
  expect(menu()).not.toBeNull();
  input("");
  expect(choices().find(item => item.dataset.value === "上海")!.getAttribute("aria-pressed")).toBe("false");
  key(search(), "ArrowDown");
  expect(document.activeElement).toBe(choices()[0]);
  key(choices()[0], "Escape");
  expect(menu()).toBeNull();
  expect(ws.history.canUndo()).toBe(false);
});

it("adds a blank to the existing filter and clears just that column without changing sort order", () => {
  const filter = ws.sheet().autoFilter;
  filter.addFilter(0, "in", ["上海"]);
  filter.addFilter(1, "custom-and", ["greaterThan", "1"]);
  filter.setSort(1, "asc", true);
  ws.sheet().refreshFilterView();
  ws.openFilterMenu(0);
  input("空白");
  menu()!.querySelector<HTMLInputElement>('[type="checkbox"]')!.click();
  button("ok").click();
  expect([...filter.hiddenRows]).toEqual([1, 2, 4]);
  ws.openFilterMenu(1);
  expect(choices().map(item => item.dataset.value)).toEqual(["3", "5"]);
  button("cancel").click();
  ws.openFilterMenu(0);
  button("clear-column").click();
  expect([...filter.hiddenRows]).toEqual([1]);
  expect(filter.getFilter(0)).toBeUndefined();
  expect(filter.getFilter(1)?.operator).toBe("custom-and");
  expect(filter.sort?.order).toBe("asc");
  ws.history.undo();
  expect([...filter.hiddenRows]).toEqual([1, 2, 4]);
});

it("limits the initial list, searches unloaded values, and selects all matches across pages", () => {
  setLocale("en");
  const sheet = ws.sheet();
  sheet.autoFilter.ref = "A1:A1001";
  for (let ri = 1; ri <= 1000; ri++) sheet.rows.setCellText(ri, 0, "Code-" + ri);
  ws.openFilterMenu(0);
  expect(search().placeholder).toBe("Search");
  expect(choices()).toHaveLength(100);
  button("more").click();
  expect(choices()).toHaveLength(200);
  input("CODE-9");
  expect(choices()).toHaveLength(100);
  button("ok").click();
  expect(sheet.autoFilter.getFilter(0)?.value).toHaveLength(111);
  expect(sheet.autoFilter.hiddenRows.has(999)).toBe(false);
  expect(sheet.autoFilter.hiddenRows.size).toBe(889);
});

it("supports the filter toggle shortcut without modifying a read-only sheet", () => {
  const toggle = () => key(ws.capture, "L", { ctrlKey: true, shiftKey: true });
  toggle();
  expect(ws.sheet().autoFilter.active()).toBe(false);
  toggle();
  expect(ws.sheet().autoFilter.active()).toBe(true);
  ws.setReadOnly(true);
  toggle();
  key(ws.capture, "ArrowDown", { altKey: true });
  expect(ws.sheet().autoFilter.active()).toBe(true);
  expect(menu()).toBeNull();
});

const form = () => document.querySelector<HTMLFormElement>("dialog[open] form")!;
const field = (name: string) => form().elements.namedItem(name) as HTMLInputElement;
function change(name: string, value: string) {
  field(name).value = value;
  field(name).dispatchEvent(new Event("change", { bubbles: true }));
}
const submit = () => form().querySelector<HTMLButtonElement>("[type=submit]")!.click();

it("uses the clicked column, validates bounds and includes both endpoints", () => {
  const filter = ws.sheet().autoFilter;
  ws.openFilterMenu(1);
  button("custom-filter").click();
  expect(field("column").value).toBe("1");
  change("op", "between");
  change("value", "4");
  change("value2", "2");
  submit();
  expect(form().querySelector("p")!.textContent).toBeTruthy();
  change("value", "200%");
  change("value2", "4");
  submit();
  expect([...filter.hiddenRows]).toEqual([1, 5]);
  ws.history.undo();
  expect(filter.hiddenRows.size).toBe(0);
});

it("round trips literal wildcard characters and an explicit blank in an OR filter", async () => {
  const sheet = ws.sheet();
  sheet.rows.setCellText(1, 0, "a*?~b");
  openCriteria(ws, sheet.autoFilter.range(), 0);
  change("op", "contains");
  change("value", "*?~");
  change("join", "custom-or");
  change("op2", "blank");
  submit();
  expect([...sheet.autoFilter.hiddenRows]).toEqual([2, 3, 4]);
  const reopened = (await prepareXlsxWorkbook(await ws.exportXlsx())).active();
  expect(reopened.autoFilter.filters[0].value).toEqual(["equal", "*~*~?~~*", "equal", ""]);
  expect([...reopened.autoFilter.hiddenRows]).toEqual([2, 3, 4]);
  openCriteria(ws, sheet.autoFilter.range(), 0);
  expect(field("op").value).toBe("contains");
  expect(field("value").value).toBe("*?~");
  expect(field("op2").value).toBe("blank");
});

it("preserves prompt text and lets users confirm warnings while giving stop rules priority", async () => {
  const confirm = vi.spyOn(window, "confirm").mockReturnValue(false);
  const alert = vi.spyOn(window, "alert").mockImplementation(() => {});
  openValidation(ws, CellRange.valueOf("A1:A2"));
  change("type", "list");
  change("first", "北京,上海");
  field("dropdown").checked = false;
  field("showPrompt").click();
  change("promptTitle", "城市");
  change("prompt", "<img>\n第二行");
  change("errorStyle", "warning");
  change("errorTitle", "检查城市");
  change("error", "请选择城市");
  submit();
  const entries = [{ ri: 1, ci: 0, text: "abc" }];
  expect(ws.acceptsInput(entries)).toBe(false);
  expect(confirm).toHaveBeenCalledWith(expect.stringContaining("请选择城市"));
  confirm.mockReturnValue(true);
  expect(ws.acceptsInput(entries)).toBe(true);
  const reopened = (await prepareXlsxWorkbook(await ws.exportXlsx())).active();
  expect(reopened.dataValidations[0].attributes).toMatchObject({
    showDropDown: "1", showInputMessage: "1", promptTitle: "城市", prompt: "<img>\n第二行",
    errorStyle: "warning", errorTitle: "检查城市", error: "请选择城市",
  });
  openValidation(ws, CellRange.valueOf("B2"));
  change("type", "list");
  change("first", "1,2");
  change("errorStyle", "stop");
  submit();
  confirm.mockClear();
  expect(ws.acceptsInput([...entries, { ri: 1, ci: 1, text: "3" }])).toBe(false);
  expect(alert).toHaveBeenCalledWith(expect.stringContaining("B2"));
  expect(confirm).not.toHaveBeenCalled();
});
