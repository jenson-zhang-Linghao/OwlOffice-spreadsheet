import { t } from "../../i18n/locale";
import { compactRows, splitChanges, splitRows, uniqueRows } from "../../edit/dataTools";
import { ReplaceCellsCommand, type CellReplacement } from "../../edit/ReplaceCellsCommand";
import { numericInput } from "../../edit/dataValidation";
import { sortByKeys, type SortKey } from "../../edit/sortCells";
import { CellRange } from "../../model/CellRange";
import { hasValue, currentRegion } from "../../model/SheetRegion";
import { spillRange } from "../../model/FormulaSpills";
import type { Workspace } from "../workspace/Workspace";
import { columnLabel, dataDialog, dataRows, fillColumns, headerCheck } from "./DataDialog";
import { openCriteria, openValidation } from "./RuleDialogs";

export function runDataCommand(ws: Workspace, command: string): void {
  ws.formulaBarCommit?.();
  ws.commitEdit("none");
  if (!ws.canMutateStructure()) return ws.onLockedEdit?.();
  if (command === "clear" || command === "reapply") return ws.homeCommands.run("filter-" + command);
  if (command === "filter") return ws.toggleAutoFilter();
  if (ws.selection.ranges().length !== 1) return window.alert(t("请选择一个连续区域。"));
  const sheet = ws.sheet();
  const selected = ws.selection.range.clone();
  if (command === "validation") return openValidation(ws, selected);
  let range = selected.clone();
  const filter = sheet.autoFilter;
  const inFilter = filter.active() && filter.range().contains(range);
  if (!selected.multiple()) range = inFilter ? filter.range() : currentRegion(sheet, selected);
  const used = sheet.usedRange();
  if (used && range.eri === sheet.rows.len - 1) range.eri = Math.min(range.eri, used.eri);
  if (used && range.eci === sheet.cols.len - 1) range.eci = Math.min(range.eci, used.eci);
  if (command === "split") {
    if (!used) return window.alert(t("没有可处理的数据。"));
    if (selected.colCount() !== 1) return window.alert(t("分列时请选择一列数据。"));
    range.sci = range.eci = selected.sci;
    if (range.rowCount() > 0) return openSplit(ws, range);
  }
  if (!used || range.rowCount() < 2 || range.colCount() < 1) return window.alert(t("请至少选择两行数据。"));
  if (command === "custom") return openCriteria(ws, inFilter ? filter.range() : range);
  if (selected.multiple() && range.colCount() === 1) {
    const expanded = range.clone();
    const populated = (ci: number) => {
      for (let ri = range.sri; ri <= range.eri; ri++) if (hasValue(sheet.getCell(ri, ci))) return true;
      return false;
    };
    while (expanded.sci > 0 && populated(expanded.sci - 1)) expanded.sci--;
    while (expanded.eci + 1 < sheet.cols.len && populated(expanded.eci + 1)) expanded.eci++;
    if (expanded.colCount() > 1) {
      const { input, show } = dataDialog(ws, command === "dedupe" ? t("删除重复项") : t("排序"), range, `
        <output>${t("相邻列有数据。只处理当前列可能导致记录错位。")}</output>
        <label><input type="checkbox" name="expand" checked>${t("扩展选定区域至 {0}", expanded.toString())}</label>`);
      return show(() => {
        const target = input("expand").checked ? expanded : range;
        queueMicrotask(() => organize(ws, target, command));
      });
    }
  }
  organize(ws, range, command);
}

function organize(ws: Workspace, range: CellRange, command: string) {
  const sheet = ws.sheet();
  const filter = sheet.autoFilter;
  let header = filter.active() && filter.range().sri === range.sri && filter.range().contains(range);
  header ||= sheet.styledTables.some((table) => table.header && CellRange.valueOf(table.ref).sri === range.sri
    && CellRange.valueOf(table.ref).contains(range));
  // Infer headings from a change of type. For text-only data let the user decide.
  let textOnly = true;
  for (let ci = range.sci; ci <= range.eci && !header; ci++) {
    const first = sheet.getCell(range.sri, ci);
    if (!hasValue(first)) continue;
    if (typeof first?.value === "number" || numericInput(first?.text ?? "") !== undefined) {
      textOnly = false;
      continue;
    }
    for (let ri = range.sri + 1; ri <= Math.min(range.eri, range.sri + 10); ri++) {
      const cell = sheet.getCell(ri, ci);
      if (typeof cell?.value === "number" || numericInput(cell?.text ?? "") !== undefined) {
        header = true;
        break;
      }
    }
  }
  if (command === "dedupe") return openDedupe(ws, range, header || textOnly);
  if (command === "sort" || (!header && textOnly)) return openSort(ws, range, header || textOnly, command);
  if (command === "asc" || command === "desc") {
    const body = dataRows(range, header);
    const problem = checkRange(ws, body);
    if (problem) return window.alert(problem);
    replace(ws, body, sortByKeys(sheet, body, [{ column: ws.selection.ci, order: command }]));
  }
}

function checkRange(ws: Workspace, range: CellRange): string | undefined {
  if (range.rowCount() < 1 || range.colCount() < 1) return t("没有可处理的数据。");
  if (range.eci >= 16384) return t("分列结果超出工作表列数限制。");
  if (!ws.canEditRange(range) || ws.sheet().spills.entries().some((entry) => spillRange(entry).intersects(range))) return t("所选区域包含不可编辑的单元格。");
  if (ws.sheet().merges.intersects(range)) return t("请先取消所选区域中的合并单元格。");
}

function replace(ws: Workspace, range: CellRange, changes: CellReplacement[]) {
  if (!changes.length) return;
  const sheet = ws.sheet();
  const before = sheet.captureFilter();
  const edit = new ReplaceCellsCommand(ws, changes);
  if (!before.ref || !before.sort || !CellRange.valueOf(before.ref).intersects(range)) return ws.history.do(edit);
  ws.history.do({
    do() { sheet.restoreFilter({ ...before, sort: null }); edit.do(); },
    undo() { sheet.restoreFilter(before); edit.undo(); },
  });
}

function openSort(ws: Workspace, range: CellRange, header: boolean, order: string) {
  const { form, input, show } = dataDialog(ws, t("排序"), range, `
    <div class="ho-data-row"><button type="button" data-add>＋ ${t("添加条件")}</button>${headerCheck()}</div>
    <div class="ho-data-levels"></div>`);
  input("headers").checked = header;
  const add = form.querySelector<HTMLButtonElement>("[data-add]")!;
  const levels = form.querySelector<HTMLElement>(".ho-data-levels")!;
  const rows = () => [...levels.querySelectorAll<HTMLElement>(".ho-data-level")];
  function refresh() {
    add.disabled = rows().length >= range.colCount();
    rows().forEach((row, index) => {
      row.querySelector("span")!.textContent = index ? t("次要关键字") : t("主要关键字");
      row.querySelector("button")!.disabled = rows().length === 1;
      const col = row.querySelector("select")!;
      if (col.value) fillColumns(col, ws, range, input("headers").checked, Number(col.value));
    });
  }
  function append() {
    const used = new Set(rows().map((row) => Number(row.querySelector("select")!.value)));
    let column = used.size ? range.sci : ws.selection.ci;
    while (used.has(column)) column++;
    const row = document.createElement("div");
    row.className = "ho-data-level";
    row.innerHTML = `<span></span><select name="column" aria-label="${t("列")}"></select>
      <select name="order" aria-label="${t("次序")}"><option value="asc">${t("升序")}</option><option value="desc">${t("降序")}</option></select>
      <button type="button" aria-label="${t("删除条件")}">×</button>`;
    fillColumns(row.querySelector("select")!, ws, range, input("headers").checked, column);
    row.querySelector("button")!.onclick = () => { row.remove(); refresh(); };
    if (!rows().length && order === "desc") row.querySelector<HTMLSelectElement>("[name=order]")!.value = order;
    levels.append(row);
    refresh();
  }
  add.onclick = append;
  input("headers").onchange = refresh;
  append();
  show(() => {
    const keys = rows().map((row): SortKey => ({
      column: Number(row.querySelector("select")!.value),
      order: row.querySelector<HTMLSelectElement>("[name=order]")!.value === "desc" ? "desc" : "asc",
    }));
    if (new Set(keys.map((key) => key.column)).size !== keys.length) return t("同一列不能重复用作排序关键字。");
    const data = dataRows(range, input("headers").checked);
    const error = checkRange(ws, data);
    if (error) return error;
    replace(ws, data, sortByKeys(ws.sheet(), data, keys));
  });
}

function openDedupe(ws: Workspace, range: CellRange, header: boolean) {
  const { form, input, submit, show } = dataDialog(ws, t("删除重复项"), range, `
    <div class="ho-data-row"><label><input name="all" type="checkbox" checked>${t("全选")}</label>${headerCheck()}</div>
    <div class="ho-data-columns"></div><output></output>`);
  input("headers").checked = header;
  const list = form.querySelector(".ho-data-columns")!;
  const columns: HTMLInputElement[] = [];
  for (let ci = range.sci; ci <= range.eci; ci++) {
    const label = document.createElement("label");
    const checkbox = document.createElement("input");
    checkbox.type = "checkbox";
    checkbox.checked = true;
    checkbox.value = String(ci);
    label.append(checkbox, document.createElement("span"));
    list.append(label);
    columns.push(checkbox);
  }
  function preview() {
    const headers = input("headers").checked;
    const data = dataRows(range, headers);
    const selected = columns.filter((col) => col.checked).map((col) => Number(col.value));
    const keep = selected.length ? uniqueRows(ws.sheet(), data, selected) : [];
    for (const col of columns) col.nextElementSibling!.textContent = columnLabel(ws, range, Number(col.value), headers);
    input("all").checked = columns.length === selected.length;
    input("all").indeterminate = !!selected.length && !input("all").checked;
    submit.disabled = !selected.length || keep.length === data.rowCount();
    form.querySelector("output")!.textContent = selected.length
      ? t("保留首次出现的记录，将删除 {0} 行，保留 {1} 行。", data.rowCount() - keep.length, keep.length)
      : t("请至少选择一列。");
    return { data, keep };
  }
  form.onchange = (event) => {
    if (event.target === input("all")) for (const col of columns) col.checked = input("all").checked;
    preview();
  };
  preview();
  show(() => {
    const { data, keep } = preview();
    const problem = checkRange(ws, data);
    if (problem) return problem;
    replace(ws, data, compactRows(ws.sheet(), data, keep));
  });
}

function openSplit(ws: Workspace, range: CellRange) {
  const { form, input, select, submit, show } = dataDialog(ws, t("分列"), range, `
    <label>${t("分隔符")}<select name="separator">
      <option value=",">${t("逗号")}</option><option value="tab">${t("制表符")}</option>
      <option value=";">${t("分号")}</option><option value=" ">${t("空格")}</option>
      <option value="other">${t("其他")}</option>
    </select><input name="other" aria-label="${t("自定义分隔符")}" maxlength="8" hidden></label>
    <label><input type="checkbox" name="merge">${t("连续分隔符视为单个处理")}</label>
    <div class="ho-data-preview"><table></table></div><output></output>`);
  function preview() {
    const option = select("separator").value;
    input("other").hidden = option !== "other";
    const sep = option === "tab" ? "\t" : option === "other" ? input("other").value : option;
    const result = splitRows(ws.sheet(), range, sep, input("merge").checked);
    const table = form.querySelector("table")!;
    table.replaceChildren();
    for (const fields of result.rows.slice(0, 6)) {
      const row = table.insertRow();
      for (const text of fields.slice(0, 16)) row.insertCell().textContent = text;
    }
    submit.disabled = result.range.colCount() < 2;
    form.querySelector("output")!.textContent = submit.disabled ? t("未找到分隔符。")
      : t("按文本写入 {0}，共 {1} 列。", result.range.toString(), result.range.colCount());
    return result;
  }
  form.oninput = preview;
  preview();
  show(() => {
    const { rows, range: dest, overwrite } = preview();
    const problem = checkRange(ws, dest);
    if (problem) return problem;
    if (overwrite && !window.confirm(t("目标区域已有数据，是否覆盖？"))) return false;
    replace(ws, dest, splitChanges(ws.sheet(), dest, rows));
    ws.selection.setRange(dest.sri, dest.sci, dest.eri, dest.eci, ws.sheet());
    ws.emitUi();
  });
}
