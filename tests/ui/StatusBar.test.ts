import { afterEach, expect, it } from "vitest";
import { Sheet } from "../../src/model/Sheet";
import { Selection } from "../../src/selection/Selection";
import { StatusBar } from "../../src/ui/statusbar/StatusBar";
import type { Workspace } from "../../src/ui/workspace/Workspace";

afterEach(() => document.body.replaceChildren());

it("opens the status bar Easter egg on the fifth rapid click and resets after a pause or dismissal", () => {
  const sheet = new Sheet("工作表");
  const workspace = {
    sheet: () => sheet,
    sheetZoom: () => sheet.viewZoom,
    selection: new Selection(),
    isFillLocked: () => false,
    isReadOnly: () => false,
    editControlEnabled: () => false,
    overlayHost: document.body,
  } as Workspace;
  const host = document.body.appendChild(document.createElement("div"));
  new StatusBar(host, workspace);
  const status = host.querySelector<HTMLButtonElement>("[data-status-mode]")!;

  function clickAt(timeStamp: number): void {
    const click = new MouseEvent("click");
    Object.defineProperty(click, "timeStamp", { value: timeStamp });
    status.dispatchEvent(click);
  }

  for (const time of [100, 200, 300, 400]) clickAt(time);
  expect(document.querySelector("dialog")).toBeNull();
  for (const time of [1000, 1100, 1200, 1300]) clickAt(time);
  expect(document.querySelector("dialog")).toBeNull();
  clickAt(1400);
  const dialog = document.querySelector("dialog")!;
  expect(dialog.open).toBe(true);
  expect(dialog.textContent).toContain("张劲涛（zhangjintao）");
  dialog.close();
  clickAt(1500);
  expect(document.querySelector("dialog")).toBeNull();
});
