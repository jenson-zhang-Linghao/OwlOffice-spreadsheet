import { readFileSync } from "node:fs";
import { expect, it, vi } from "vitest";
import { createSpreadsheet } from "../../src/spreadsheet";
import { parseXlsWorkbook } from "../../src/io/xls/readXlsWorkbook";

it("keeps the XLS source for unchanged exports and uses BIFF8 after editing in the formula bar", async () => {
  const host = document.body.appendChild(document.createElement("main"));
  const ctx = new Proxy({ measureText: () => ({ width: 8 }) }, {
    get: (target, key) => Reflect.get(target, key) ?? (() => {}),
  });
  const canvas = vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(ctx as unknown as CanvasRenderingContext2D);
  const saved: File[] = [];
  const warnings: string[] = [];
  const app = createSpreadsheet(host, {
    onSave: file => { saved.push(file); },
    onImportWarnings: () => {},
    onExportWarnings: items => warnings.push(...items),
  });
  try {
    const input = new Uint8Array(readFileSync("tests/fixtures/legacy-workbook.xls"));
    await app.open(new File([input], "销售.XLS"));
    const original = await app.exportFile();
    expect(original.name).toBe("销售.XLS");
    expect(new Uint8Array(await original.arrayBuffer())).toEqual(input);
    expect(warnings).toEqual([]);
    const bar = host.querySelector<HTMLTextAreaElement>(".ho-sheet-fx-input")!;
    bar.focus();
    bar.value = "新标题";
    bar.dispatchEvent(new Event("input", { bubbles: true }));
    host.querySelector<HTMLButtonElement>('[data-act="save"]')!.click();
    await vi.waitFor(() => expect(saved).toHaveLength(1));
    expect(saved[0].name).toBe("销售.XLS");
    expect(saved[0].type).toBe("application/vnd.ms-excel");
    expect(warnings).toEqual([]);
    expect(parseXlsWorkbook(await saved[0].arrayBuffer()).active().getCell(1, 3)?.note).toBe("这是一条中文备注");
    expect(parseXlsWorkbook(await saved[0].arrayBuffer()).active().getCell(0, 0)?.text).toBe("新标题");
    expect(parseXlsWorkbook(await (await app.exportFile()).arrayBuffer()).active().getCell(0, 0)?.text).toBe("新标题");
    await app.open(new File(["A,B"], "test.csv"));
    expect((await app.exportFile()).name).toBe("test.csv");
  } finally {
    app.destroy();
    canvas.mockRestore();
    host.remove();
  }
});

it("cancels a lossy XLS toolbar save and allows retrying without losing the edit", async () => {
  const host = document.body.appendChild(document.createElement("main"));
  const ctx = new Proxy({ measureText: () => ({ width: 8 }) }, {
    get: (target, key) => Reflect.get(target, key) ?? (() => {}),
  });
  const canvas = vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(ctx as unknown as CanvasRenderingContext2D);
  const confirm = vi.spyOn(window, "confirm").mockReturnValueOnce(false).mockReturnValue(true);
  const saved: File[] = [];
  const app = createSpreadsheet(host, { onSave: file => { saved.push(file); }, onImportWarnings() {} });
  try {
    const input = new Uint8Array(readFileSync("tests/fixtures/legacy-workbook.xls"));
    const original = [0x5a, 1, 0, 0, 0, 0, 0xc0, 0x44, 1, 0, 1, 0xc0, 3];
    const offset = input.findIndex((_, i) => original.every((value, j) => input[i + j] === value));
    expect(offset).toBeGreaterThan(0);
    input[offset] = 0xff;
    await app.open(new File([input], "销售.xls"));
    const bar = host.querySelector<HTMLTextAreaElement>(".ho-sheet-fx-input")!;
    bar.focus();
    bar.value = "新标题";
    bar.dispatchEvent(new Event("input", { bubbles: true }));
    const save = host.querySelector<HTMLButtonElement>('[data-act="save"]')!;
    save.click();
    await vi.waitFor(() => expect(confirm).toHaveBeenCalledWith(expect.stringMatching(/销售数据.*原公式将丢失.*C2/)));
    expect(saved).toHaveLength(0);
    save.click();
    await vi.waitFor(() => expect(saved).toHaveLength(1));
    const sheet = parseXlsWorkbook(await saved[0].arrayBuffer()).active();
    expect(sheet.getCell(0, 0)?.text).toBe("新标题");
    expect(sheet.getCell(1, 2)?.value).toBe(500.25);
  } finally {
    app.destroy();
    confirm.mockRestore();
    canvas.mockRestore();
    host.remove();
  }
});
