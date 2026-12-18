import { afterEach, beforeEach, expect, it, vi } from "vitest";
import { Workspace } from "../../src/ui/workspace/Workspace";
import { FormulaBar } from "../../src/ui/formulabar/FormulaBar";

const host = document.createElement("main");
const bar = document.createElement("div");
let ws: Workspace;
beforeEach(() => {
  document.body.append(host, bar);
  const context = new Proxy({ measureText: () => ({ width: 8 }) }, {
    get: (target, key) => Reflect.get(target, key) ?? (() => {}),
  });
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  ws = new Workspace(host);
  const fx = new FormulaBar(bar, ws, () => {});
  ws.onUi(() => fx.sync());
});

afterEach(() => {
  ws.destroy();
  host.remove();
  bar.remove();
  vi.restoreAllMocks();
});

function key(target: HTMLElement, key: string, meta = false) {
  const event = new KeyboardEvent("keydown", { bubbles: true, cancelable: true, key, ctrlKey: !meta, metaKey: meta });
  target.dispatchEvent(event);
  return event.defaultPrevented;
}

it("fills down and right from one edge and supports a single destination", () => {
  const sheet = ws.sheet();
  sheet.rows.setCellText(0, 1, "=$A1+B$5");
  ws.selection.setRange(0, 1, 2, 1);
  expect(key(ws.capture, "d")).toBe(true);
  expect(sheet.getCell(2, 1)?.text).toBe("=$A3+B$5");
  ws.selection.set(2, 2);
  expect(key(ws.capture, "r", true)).toBe(true);
  expect(sheet.getCell(2, 2)?.text).toBe("=$A3+C$5");
  ws.history.undo();
  expect(sheet.getCell(2, 2)).toBeUndefined();
  ws.history.undo();
  expect(sheet.getCell(1, 1)).toBeUndefined();
  expect(sheet.getCell(2, 1)).toBeUndefined();
});

it.each(["grid","formula bar"])("applies Ctrl+Enter from the %s as one operation", source => {
  const sheet = ws.sheet();
  sheet.rows.setCellText(0, 0, "5");
  sheet.rows.setCellText(1, 0, "8");
  ws.selection.setRange(0, 1, 1, 2);
  const text = "=$A1+1";
  if (source === "grid") {
    ws.enterEdit(text);
    key(ws.editor, "Enter");
  } else {
    const input = bar.querySelector("textarea")!;
    input.focus();
    input.value = text;
    input.dispatchEvent(new Event("input"));
    key(input, "Enter", true);
  }
  expect(ws.selection.range.toString()).toBe("B1:C2");
  expect(sheet.getCell(1, 2)).toMatchObject({ text: "=$A2+1", value: 9 });
  expect(sheet.getCell(0, 1)?.value).toBe(6);
  ws.history.undo();
  expect(sheet.getCell(0, 1)).toBeUndefined();
  expect(sheet.getCell(1, 2)).toBeUndefined();
  ws.history.redo();
  expect(sheet.getCell(1, 2)?.value).toBe(9);
});

it("checks validation and read-only policy before modifying any destination", () => {
  const alert = vi.spyOn(window, "alert").mockImplementation(() => {});
  const sheet = ws.sheet();
  sheet.rows.setCellText(0, 0, "42");
  sheet.dataValidations = [{ attributes: { type: "whole", sqref: "A3", operator: "lessThan" }, formula1: "10" }];
  ws.selection.setRange(0, 0, 2, 0);
  key(ws.capture, "d");
  expect(ws.enterSelection("20")).toBe(false);
  expect(alert).toHaveBeenCalledTimes(2);
  expect(sheet.getCell(0, 0)?.text).toBe("42");
  expect(sheet.getCell(1, 0)).toBeUndefined();
  expect(ws.history.canUndo()).toBe(false);
  ws.setReadOnly(true);
  expect(ws.enterSelection("5")).toBe(false);
  expect(sheet.getCell(2, 0)).toBeUndefined();
});

it("copies only filtered-in rows and translates formulas from the actual source rows", () => {
  const sheet = ws.sheet();
  ["Header","Y","N","Y"].forEach((text, ri) => {
    sheet.rows.setCellText(ri, 0, text);
    sheet.rows.setCellText(ri, 1, "=A" + (ri + 1));
  });
  sheet.autoFilter.ref = "A1:B4";
  sheet.autoFilter.addFilter(0, "in", ["Y"]);
  sheet.refreshFilterView();
  ws.selection.setRange(1, 0, 3, 1);
  expect(ws.copy()).toBe("Y\t=A2\nY\t=A4");
  ws.selection.set(5, 0);
  ws.pasteInternal();
  expect(ws.selection.range.toString()).toBe("A6:B7");
  expect(sheet.getCell(6, 1)?.text).toBe("=A7");
  ws.history.undo();
  ws.selection.set(5, 0);
  ws.pasteInternal("transpose");
  expect(sheet.getCell(6, 1)?.text).toBe("=A7");
  expect(sheet.getCell(2, 0)?.text).toBe("N");
});

it("uses the visible row above and leaves filtered-out values untouched", () => {
  const sheet = ws.sheet();
  sheet.autoFilter.ref = "A1:B4";
  sheet.autoFilter.addFilter(0, "in", ["Y"]);
  ["Y", "N", "Y"].forEach((flag, i) => sheet.rows.setCellText(i + 1, 0, flag));
  sheet.rows.setCellText(1, 1, "source");
  sheet.rows.setCellText(2, 1, "hidden");
  sheet.refreshFilterView();
  ws.selection.set(3, 1);
  key(ws.capture, "d");
  expect(sheet.getCell(3, 1)?.text).toBe("source");
  ws.selection.setRange(1, 1, 3, 1);
  ws.enterSelection("new");
  expect(sheet.getCell(1, 1)?.text).toBe("new");
  expect(sheet.getCell(2, 1)?.text).toBe("hidden");
  expect(sheet.getCell(3, 1)?.text).toBe("new");
});
