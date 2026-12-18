import { afterEach, beforeEach, expect, it, vi } from "vitest";
import { Workspace } from "../../src/ui/workspace/Workspace";
import { displayStyleForSheet } from "../../src/model/HomeStyles";
import { prepareXlsxWorkbook } from "../../src/io/xlsx/prepareXlsxWorkbook";

const host = document.createElement("main");
let ws: Workspace;
beforeEach(() => {
  document.body.append(host);
  const context = new Proxy({ measureText: () => ({ width: 8 }) }, {
    get: (target, key) => Reflect.get(target, key) ?? (() => {}),
  });
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  ws = new Workspace(host);
  ws.sheet().conditionalRules = [
    { ref: "A1:A2", kind: "greaterThan", first: 10, fill: "#ffeeff" },
    { ref: "C1:C3", kind: "duplicate" },
  ];
});

afterEach(() => {
  ws.destroy();
  document.querySelectorAll("dialog").forEach(el => el.remove());
  host.remove();
  vi.restoreAllMocks();
});

const form = () => document.querySelector<HTMLFormElement>(".ho-rule-manager")!;
const click = (selector: string) => form().querySelector<HTMLButtonElement>(selector)!.click();
function change(name: string, value: string) {
  const field = form().querySelector<HTMLInputElement>(`[name="${name}"]`)!;
  field.value = value;
  field.dispatchEvent(new Event("change", { bubbles: true }));
}

it("filters by selection and discards staged changes on cancel", () => {
  ws.homeCommands.run("condition-manage");
  change("scope", "selection");
  expect(form().querySelectorAll("[data-index]")).toHaveLength(1);
  click("[data-rule=delete]");
  expect(form().querySelectorAll("[data-index]")).toHaveLength(0);
  click("[data-cancel]");
  expect(ws.sheet().conditionalRules).toHaveLength(2);
  expect(ws.history.canUndo()).toBe(false);
});

it("validates before applying, and reorders, edits and deletes in one undo step", () => {
  const before = ws.sheet().conditionalRules;
  ws.homeCommands.run("condition-manage");
  change("ref", "$XFE$1");
  click("[type=submit]");
  expect(form().querySelector("[role=alert]")?.textContent).toContain("A1:D9");
  expect(ws.sheet().conditionalRules).toBe(before);
  change("ref", "$B$1:$B$3");
  change("kind", "between");
  change("first", "5");
  change("second", "2");
  click("[type=submit]");
  expect(form().querySelector("[role=alert]")?.textContent).toContain("最大值");
  change("second", "12");
  click("[data-rule=down]");
  click('[data-index="0"]');
  click("[data-rule=delete]");
  click("[type=submit]");
  expect(ws.sheet().conditionalRules).toMatchObject([{ ref: "B1:B3", kind: "between", first: 5, second: 12 }]);
  ws.history.undo();
  expect(ws.sheet().conditionalRules).toBe(before);
  ws.history.redo();
  expect(ws.sheet().conditionalRules).toHaveLength(1);
});

it("saves a formula, colors, relative references and stop flag to XLSX in priority order", async () => {
  ws.sheet().rows.setCellText(0, 1, "10");
  ws.sheet().rows.setCellText(1, 1, "20");
  ws.selection.setRange(0, 0, 1, 0);
  ws.homeCommands.run("condition-new");
  change("kind", "expression");
  change("first", "=$B1>15");
  change("fill", "#12ac56");
  click("[name=stop]");
  click("[type=submit]");
  expect(ws.sheet().conditionalRules[0].first).toBe("$B1>15");
  const reopened = (await prepareXlsxWorkbook(await ws.exportXlsx())).active();
  expect(reopened.conditionalRules.map(rule => rule.kind)).toEqual(["expression", "greaterThan", "duplicate"]);
  expect(reopened.conditionalRules[0]).toMatchObject({ ref: "A1:A2", first: "$B1>15", stopIfTrue: true });
  const style = displayStyleForSheet(reopened);
  expect(style(0, 0).bgcolor?.toLowerCase()).not.toBe("#12ac56");
  expect(style(1, 0).bgcolor?.toLowerCase()).toBe("#12ac56");
});

it("combines independent properties and respects stop if true", () => {
  const sheet = ws.sheet();
  sheet.conditionalRules = [
    { ref: "A1", kind: "expression", first: "1=1", color: "#ac1010" },
    { ref: "A1", kind: "expression", first: "1=1", color: "#101010", fill: "#123456" },
  ];
  expect(displayStyleForSheet(sheet)(0, 0)).toMatchObject({ color: "#ac1010", bgcolor: "#123456" });
  sheet.conditionalRules[0].stopIfTrue = true;
  expect(displayStyleForSheet(sheet)(0, 0).bgcolor).not.toBe("#123456");
});

it("does not commit a pending manager when the host locks the sheet", () => {
  ws.homeCommands.run("condition-manage");
  click("[data-rule=delete]");
  ws.setReadOnly(true);
  click("[type=submit]");
  expect(ws.sheet().conditionalRules).toHaveLength(2);
});
