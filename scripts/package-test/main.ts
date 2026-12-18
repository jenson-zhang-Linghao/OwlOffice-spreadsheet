import { createSpreadsheet, type SpreadsheetOptions } from "@owloffice/spreadsheet";
import "@owloffice/spreadsheet/style.css";

const host = document.querySelector("main")!;
const button = (selector: string) => document.querySelector<HTMLButtonElement>(selector)!;
const action = (id: string) => button(`[data-act="${id}"]`);
const tab = (id: string) => button(`[data-ribbon-tab="${id}"]`).click();
function check(ok: boolean, message: string) {
  if (!ok) throw new Error(message);
}

async function fixture(name: string) {
  const response = await fetch("./" + name);
  if (!response.ok) throw new Error(name);
  return new File([await response.blob()], name);
}

async function run() {
  const saved: File[] = [];
  let upload: Promise<void> | undefined;
  const warnings: string[] = [];
  const options: SpreadsheetOptions = {
    locale: "zh-CN", showBrowseMode: true, toolbarButtons: { open: false },
    onSave: file => { saved.push(file); return upload; },
    onImportWarnings: () => {},
    onExportWarnings: items => warnings.push(...items),
    onError: error => { throw error; },
  };
  const app = createSpreadsheet(host, options);
  try {
    check(getComputedStyle(host.firstElementChild!).display === "flex", "missing styles");
    check(action("open").hidden, "toolbar config");
    app.setToolbarButtons({ open: true });
    check(!action("open").hidden, "restore Open");
    app.setLocale("en");
    action("browse-mode").click();
    check(!action("save").getClientRects().length, "browse toolbar");
    button(".ho-sheet-browse-exit").click();
    app.setReadOnly(true);
    tab("review");
    check(action("review-read-only").disabled, "host read-only");
    await app.exportFile().then(() => { throw new Error("exported read-only workbook"); }, () => {});
    app.setReadOnly(false);
    app.setLocale("zh-CN");

    const original = await fixture("legacy-workbook.xls");
    await app.open(original);
    const copy = new Uint8Array(await (await app.exportFile()).arrayBuffer());
    const source = new Uint8Array(await original.arrayBuffer());
    check(copy.length === source.length && copy.every((v, i) => v === source[i]), "unmodified XLS bytes");
    const bar = document.querySelector<HTMLTextAreaElement>(".ho-sheet-fx-input")!;
    button('.ho-sheet-tab[data-sheet="1"]').click();
    const switched = await app.exportFile();
    const updated = new Uint8Array(await switched.arrayBuffer());
    check(updated.length === source.length && updated.filter((v, i) => v !== source[i]).length === 3, "XLS tab-only save");
    await app.open(switched);
    check(button('.ho-sheet-tab[data-sheet="1"]').getAttribute("aria-selected") === "true" && bar.value === "20", "XLS active tab");
    button('.ho-sheet-tab[data-sheet="0"]').click();
    bar.focus();
    bar.value = "保存测试";
    bar.dispatchEvent(new Event("input", { bubbles: true }));
    action("save").click();
    for (let i = 0; i < 100 && !saved.length; i++) await new Promise(resolve => setTimeout(resolve, 50));
    check(saved[0]?.name === original.name && saved[0]?.type === "application/vnd.ms-excel", "onSave XLS");
    await app.open(saved[0]);
    check(bar.value === "保存测试" && !warnings.length, "reopened XLS edit");
    tab("data");
    action("data-filter").click();
    await app.exportFile();
    check(warnings.some(message => message.includes("筛选")), "XLS compatibility warnings");

    await app.open(await fixture("legacy-extended-charts.xls"));
    check(host.querySelectorAll(".ho-sheet-chart-card").length === 9, "XLS chart count");
    bar.focus();
    bar.value = "修改后";
    bar.dispatchEvent(new Event("input", { bubbles: true }));
    await app.open(await app.exportFile());
    check(host.querySelectorAll(".ho-sheet-chart-card").length === 9, "XLS charts after rebuild");

    const csv = "编号,城市\r\n2,上海\r\n1,北京\r\n1,北京\r\n";
    await app.open(new File([csv], "城市.csv"));
    tab("data");
    action("data-asc").click();
    action("data-dedupe").click();
    button("dialog[open] [type=submit]").click();
    const result = await app.exportFile();
    check(result.name === "城市.csv" && await result.text() === "编号,城市\r\n1,北京\r\n2,上海\r\n", "CSV sort and dedupe");
    action("undo").click();
    action("undo").click();
    check(await (await app.exportFile()).text() === csv, "CSV undo");

    // Keep an upload pending while two newer versions are requested.
    let finish!: () => void;
    upload = new Promise<void>(resolve => { finish = resolve; });
    const count = saved.length;
    const saveEdit = async (value: string) => {
      bar.focus();
      bar.value = value;
      bar.dispatchEvent(new Event("input", { bubbles: true }));
      action("save").click();
      await new Promise(resolve => setTimeout(resolve, 0));
    };
    await saveEdit("旧版");
    await saveEdit("中间版");
    await saveEdit("最新");
    check(saved.length === count + 1, "overlapping host uploads");
    finish();
    await new Promise(resolve => setTimeout(resolve, 0));
    upload = undefined;
    check(saved.length === count + 2 && (await saved[count + 1].text()).startsWith("最新,城市"), "last edit");

    await app.open(new File(['"编号,姓名"\r\n"001,小王"\r\n'], "分列.csv"));
    tab("data");
    action("data-split").click();
    button("dialog[open] [type=submit]").click();
    check(await (await app.exportFile()).text() === "编号,姓名\r\n001,小王\r\n", "CSV split");

    await app.open(await fixture("import-sample.xlsx"));
    const xlsx = await app.exportFile();
    check(xlsx.name === "import-sample.xlsx" && xlsx.type.endsWith("spreadsheetml.sheet"), "XLSX export");
    await app.open(xlsx);
    tab("data");
    action("data-validation").click();
    const type = document.querySelector<HTMLSelectElement>('dialog[open] [name=type]')!;
    type.value = "list";
    type.dispatchEvent(new Event("change"));
    const values = 'dialog[open] [name=first]';
    document.querySelector<HTMLInputElement>(values)!.value = "上海,北京";
    button("dialog[open] [type=submit]").click();
    await app.open(await app.exportFile());
    tab("data");
    action("data-validation").click();
    check(document.querySelector<HTMLInputElement>(values)!.value === "上海,北京", "XLSX validation");
    button("dialog[open] [data-cancel]").click();
  } finally {
    app.destroy();
  }
  check(!host.childElementCount, "destroy");
  createSpreadsheet(host).destroy();
}

run().then(() => report("ok"), error => report(String(error)));
function report(message: string) {
  host.textContent = message;
  return fetch("/__result", { method: "POST", body: message });
}
