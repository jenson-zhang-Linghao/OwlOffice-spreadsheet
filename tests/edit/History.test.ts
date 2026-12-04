import { describe, expect, it } from "vitest";
import type { EditHost } from "../../src/edit/EditHost";
import { History } from "../../src/edit/History";
import { captureDimensionSizes, ResizeCommand } from "../../src/edit/ResizeCommand";
import { SetCellCommentCommand } from "../../src/edit/SetCellCommentCommand";
import { SetCellNoteCommand } from "../../src/edit/SetCellNoteCommand";
import { SetCellTextCommand } from "../../src/edit/SetCellTextCommand";
import { FormulaEngine } from "../../src/formula/FormulaEngine";
import { Sheet } from "../../src/model/Sheet";

function host(sheet: Sheet): EditHost {
  const engine = new FormulaEngine();
  return {
    sheet: () => sheet,
    engine: () => engine,
    afterChange() {},
  };
}

describe("history", () => {
  it("blocks edits and history replay while read-only and preserves the history", () => {
    const sheet = new Sheet("数据");
    let readOnly = false;
    const history = new History(() => !readOnly);
    const editHost = host(sheet);
    history.do(new SetCellTextCommand(editHost, 0, 0, "原值"));
    history.do(new SetCellTextCommand(editHost, 0, 0, "新值"));
    history.undo();

    readOnly = true;
    history.do(new SetCellTextCommand(editHost, 0, 0, "越过限制"));
    expect(history.undo()).toBe(false);
    expect(history.redo()).toBe(false);
    expect(sheet.getCell(0, 0)?.text).toBe("原值");

    readOnly = false;
    expect(history.redo()).toBe(true);
    expect(sheet.getCell(0, 0)?.text).toBe("新值");
    expect(history.undo()).toBe(true);
    expect(sheet.getCell(0, 0)?.text).toBe("原值");
  });

  it.each(["row", "column"] as const)("replays a disjoint %s resize as one operation", (axis) => {
    const sheet = new Sheet("数据");
    const other = new Sheet("其他");
    let active = sheet;
    const history = new History();
    if (axis === "row") sheet.rows.setHeight(1, 36);
    else sheet.cols.setWidth(1, 90);
    const before = captureDimensionSizes(sheet, axis, [1, 3]);
    const after = new Map([[1, 100], [3, 100]]);
    history.do(new ResizeCommand({ ...host(sheet), sheet: () => active }, axis, before, after));
    expect(captureDimensionSizes(sheet, axis, [1, 3])).toEqual(after);
    active = other;
    expect(history.undo()).toBe(true);
    expect(history.canUndo()).toBe(false);
    expect(captureDimensionSizes(sheet, axis, [1, 3])).toEqual(before);
    expect(captureDimensionSizes(other, axis, [1, 3])).toEqual(new Map([[1, undefined], [3, undefined]]));
    expect(history.redo()).toBe(true);
    expect(captureDimensionSizes(sheet, axis, [1, 3])).toEqual(after);
  });

  it("keeps a protected structure change on the stack until it can be replayed", () => {
    const history = new History();
    let tabs = 1;
    let protectedStructure = false;
    history.do({
      do: () => { tabs += 1; },
      undo: () => { tabs -= 1; },
      canReplay: () => !protectedStructure,
    });
    protectedStructure = true;
    expect(history.canUndo()).toBe(false);
    expect(history.undo()).toBe(false);
    expect(tabs).toBe(2);
    protectedStructure = false;
    expect(history.undo()).toBe(true);
    expect(tabs).toBe(1);
    protectedStructure = true;
    expect(history.redo()).toBe(false);
    protectedStructure = false;
    expect(history.redo()).toBe(true);
    expect(tabs).toBe(2);
  });

  it("undoes a note on its originating sheet after switching tabs", () => {
    const original = new Sheet("审阅");
    const other = new Sheet("数据");
    let active = original;
    const history = new History();
    history.do(new SetCellNoteCommand({ ...host(original), sheet: () => active }, 0, 0, "核对"));
    active = other;
    history.undo();
    expect(original.getCell(0, 0)).toBeUndefined();
    expect(other.getCell(0, 0)).toBeUndefined();
    history.redo();
    expect(original.getCell(0, 0)?.note).toBe("核对");
  });

  it("restores a comment thread on its originating sheet without changing the cell value", () => {
    const sheet = new Sheet("审阅");
    const other = new Sheet("数据");
    sheet.rows.setCellText(0, 0, "9");
    let active = sheet;
    const history = new History();
    const author = { id: "{00000000-0000-4000-8000-000000000001}", name: "作者" };
    const root = { id: "{00000000-0000-4000-8000-000000000002}", author, text: "核对数字" };
    const thread = { root, replies: [], resolved: false };
    const editHost = { ...host(sheet), sheet: () => active };
    history.do(new SetCellCommentCommand(editHost, 0, 0, thread));
    history.do(new SetCellCommentCommand(editHost, 0, 0, { ...thread, resolved: true }));
    active = other;
    expect(history.undo()).toBe(true);
    expect(sheet.getCell(0, 0)).toMatchObject({ text: "9", comment: thread });
    expect(other.getCell(0, 0)).toBeUndefined();
    expect(history.undo()).toBe(true);
    expect(sheet.getCell(0, 0)).toEqual({ text: "9" });
  });

  it("undoes and redoes cell text", () => {
    const sheet = new Sheet("s");
    const h = host(sheet);
    const history = new History();
    history.do(new SetCellTextCommand(h, 0, 0, "hello"));
    expect(sheet.getCell(0, 0)?.text).toBe("hello");
    history.undo();
    expect(sheet.getCell(0, 0)?.text).toBeUndefined();
    history.redo();
    expect(sheet.getCell(0, 0)?.text).toBe("hello");
  });
});
