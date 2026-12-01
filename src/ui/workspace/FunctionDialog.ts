import { FORMULA_GROUP_ORDER, FORMULA_ITEMS, formulaMenuLabel } from "../../formula/FormulaInsert";
import type { Workspace } from "./Workspace";

export function openFunctionDialog(workspace: Workspace): void {
  const sheet = workspace.sheet();
  const recent = workspace.formatState().recentFunctions ?? [];
  const dialog = document.createElement("dialog");
  dialog.className = "ho-sheet-page-dialog ho-sheet-function-dialog";
  dialog.setAttribute("aria-labelledby", "insert-function-title");
  dialog.innerHTML = `
    <form>
      <h2 id="insert-function-title">插入函数</h2>
      <label>搜索函数<input type="search" name="query" placeholder="输入函数名或用途" autocomplete="off" autofocus></label>
      <label>类别
        <select name="category">
          <option value="">全部函数</option>
          <option value="recent"${recent.length ? "" : " disabled"}>最近使用</option>
          ${FORMULA_GROUP_ORDER.map((category) => `<option>${category}</option>`).join("")}
        </select>
      </label>
      <label>选择函数<select name="function" size="8"></select></label>
      <p data-function-label role="status"></p>
      <footer><button type="button" data-cancel>取消</button><button type="submit">确定</button></footer>
    </form>
  `;
  const form = dialog.querySelector("form")!;
  const query = dialog.querySelector<HTMLInputElement>("[name=query]")!;
  const category = dialog.querySelector<HTMLSelectElement>("[name=category]")!;
  const list = dialog.querySelector<HTMLSelectElement>("[name=function]")!;
  const description = dialog.querySelector("[data-function-label]")!;
  const submit = dialog.querySelector<HTMLButtonElement>("[type=submit]")!;

  const updateDescription = () => {
    const item = FORMULA_ITEMS.find(({ name }) => name === list.value);
    description.textContent = item ? item.label : "未找到匹配的函数";
    submit.disabled = !item;
  };
  const updateList = () => {
    const previous = list.value;
    const keyword = query.value.trim().toUpperCase();
    const matches = FORMULA_ITEMS.filter((item) => {
      const inCategory = !category.value || item.group === category.value ||
        (category.value === "recent" && recent.includes(item.name));
      return inCategory && (item.name.includes(keyword) || item.label.includes(keyword));
    });
    if (category.value === "recent") {
      matches.sort((a, b) => recent.indexOf(a.name) - recent.indexOf(b.name));
    } else {
      matches.sort((a, b) => a.name.localeCompare(b.name));
    }
    list.replaceChildren(...matches.map((item) => new Option(formulaMenuLabel(item), item.name)));
    list.value = matches.some(({ name }) => name === previous) ? previous : matches[0]?.name ?? "";
    updateDescription();
  };

  query.addEventListener("input", updateList);
  category.addEventListener("change", updateList);
  list.addEventListener("change", updateDescription);
  list.addEventListener("dblclick", () => { if (list.value) form.requestSubmit(); });
  form.addEventListener("submit", (event) => {
    event.preventDefault();
    const name = list.value;
    if (!name) return;
    dialog.close();
    if (workspace.sheet() === sheet) workspace.insertFunction(name);
  });
  dialog.querySelector("[data-cancel]")!.addEventListener("click", () => dialog.close());
  dialog.addEventListener("close", () => dialog.remove(), { once: true });
  updateList();
  document.body.append(dialog);
  dialog.showModal();
}
