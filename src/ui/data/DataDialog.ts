import { t } from "../../i18n/locale";
import { cellDisplay } from "../../model/Cell";
import type { CellRange } from "../../model/CellRange";
import { stringAt } from "../../shared/alphabet";
import type { Workspace } from "../workspace/Workspace";

export function columnLabel(ws: Workspace, range: CellRange, ci: number, headers: boolean): string {
  const sheet = ws.sheet();
  const title = headers ? cellDisplay(sheet.getCell(range.sri, ci), sheet.getCellStyle(range.sri, ci)).trim() : "";
  return title ? `${stringAt(ci)} · ${title}` : t("列 {0}", stringAt(ci));
}

export function fillColumns(select: HTMLSelectElement, ws: Workspace, range: CellRange, headers: boolean, value: number) {
  select.replaceChildren();
  for (let ci = range.sci; ci <= range.eci; ci++) {
    const option = document.createElement("option");
    option.textContent = columnLabel(ws, range, ci, headers);
    option.value = String(ci);
    select.append(option);
  }
  select.value = String(value);
}

export function dataDialog(ws: Workspace, title: string, range: CellRange, body: string) {
  const sheet = ws.sheet();
  const dialog = document.createElement("dialog");
  dialog.className = "ho-sheet-data-dialog";
  dialog.setAttribute("aria-label", title);
  dialog.innerHTML = `<form>
    <header><h2>${title}</h2><span>${range.toString()}</span></header>
    <section>${body}</section>
    <p role="alert"></p>
    <footer><button type="button" data-cancel>${t("取消")}</button><button type="submit">${t("确定")}</button></footer>
  </form>`;
  ws.overlayHost.append(dialog);
  const form = dialog.querySelector("form")!;
  const error = form.querySelector("p")!;
  const input = (name: string) => form.elements.namedItem(name) as HTMLInputElement;
  const select = (name: string) => form.elements.namedItem(name) as HTMLSelectElement;
  const submit = form.querySelector<HTMLButtonElement>("[type=submit]")!;
  form.querySelector("[data-cancel]")!.addEventListener("click", () => dialog.close());
  dialog.addEventListener("close", () => dialog.remove(), { once: true });
  form.addEventListener("input", () => { error.textContent = ""; });
  function show(apply: () => string | void | false) {
    form.addEventListener("submit", (event) => {
      event.preventDefault();
      if (submit.disabled) return;
      if (sheet !== ws.sheet() || !ws.canMutateStructure()) {
        dialog.close();
        return;
      }
      const message = apply();
      if (message === false) return;
      if (message) error.textContent = message;
      else dialog.close();
    });
    dialog.showModal();
  }
  return { form, input, select, submit, show };
}

export function headerCheck(): string {
  return `<label><input type="checkbox" name="headers" checked>${t("数据包含标题")}</label>`;
}

export function dataRows(range: CellRange, headers: boolean): CellRange {
  const rows = range.clone();
  if (headers) rows.sri++;
  return rows;
}
