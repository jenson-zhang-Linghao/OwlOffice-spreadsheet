import { t } from "../../i18n/locale";
import { isSupportedValidationFormula, numericInput, replaceValidation, validationFormula } from "../../edit/dataValidation";
import { validationOptions } from "../../formula/validationOptions";
import { isCustomFilter } from "../../model/FilterCondition";
import { formulaBarDateText } from "../../model/NumberFormat";
import { validationAt, type DataValidation } from "../../model/WorkbookMetadata";
import type { CellRange } from "../../model/CellRange";
import type { Workspace } from "../workspace/Workspace";
import { dataDialog, fillColumns } from "./DataDialog";

function comparisons(): string {
  return `<option value="equal">${t("等于")}</option><option value="notEqual">${t("不等于")}</option>
    <option value="greaterThan">${t("大于")}</option><option value="greaterThanOrEqual">${t("大于或等于")}</option>
    <option value="lessThan">${t("小于")}</option><option value="lessThanOrEqual">${t("小于或等于")}</option>`;
}

const textFilters: Record<string, [string, string, string]> = {
  contains: ["equal", "*", "*"], notContains: ["notEqual", "*", "*"],
  starts: ["equal", "", "*"], notStarts: ["notEqual", "", "*"],
  ends: ["equal", "*", ""], notEnds: ["notEqual", "*", ""],
};

function filterOptions() {
  return comparisons() + `
    <option value="contains">${t("包含")}</option><option value="notContains">${t("不包含")}</option>
    <option value="starts">${t("开头是")}</option><option value="notStarts">${t("开头不是")}</option>
    <option value="ends">${t("结尾是")}</option><option value="notEnds">${t("结尾不是")}</option>
    <option value="blank">${t("空白")}</option><option value="nonBlank">${t("非空白")}</option>`;
}

// Use the same operator/value pairs as an Excel custom filter. Only decode
// patterns that can be represented exactly by the literal text controls.
function decodeClause(op = "equal", value?: string) {
  if (value === undefined) return { op, text: "" };
  if (!value && ["equal", "notEqual"].includes(op)) return { op: op === "equal" ? "blank" : "nonBlank", text: "" };
  for (const [key, [operator, prefix, suffix]] of Object.entries(textFilters)) {
    if (op !== operator || !value.startsWith(prefix) || !value.endsWith(suffix)) continue;
    const inner = value.slice(prefix.length, value.length - suffix.length);
    if (inner && /^(?:[^~*?]|~[~*?])+$/.test(inner)) return { op: key, text: inner.replace(/~([~*?])/g, "$1") };
  }
  return { op, text: value };
}

export function openCriteria(ws: Workspace, range: CellRange, initialColumn = ws.selection.ci) {
  const sheet = ws.sheet();
  const before = sheet.captureFilter();
  const { select, input, show, form } = dataDialog(ws, t("条件筛选"), range, `
    <label>${t("筛选列")}<select name="column"></select></label>
    <div class="ho-data-row"><select name="op" aria-label="${t("筛选条件")}">${filterOptions()}
      <option value="between">${t("介于")}</option></select>
      <input name="value" aria-label="${t("值")}" required></div>
    <select name="join" aria-label="${t("连接条件")}"><option value="custom-and">${t("与")}</option>
      <option value="custom-or">${t("或")}</option></select>
    <div class="ho-data-row"><select name="op2" aria-label="${t("第二个条件")}">${filterOptions()}</select>
      <input name="value2" placeholder="${t("可选")}" aria-label="${t("第二个值")}"></div>
    <output></output>`);
  const column = select("column");
  const join = select("join");
  const between = () => select("op").value === "between";
  const blank = (op: string) => op === "blank" || op === "nonBlank";
  fillColumns(column, ws, range, true, initialColumn);
  function update() {
    join.hidden = select("op2").hidden = between();
    input("value").disabled = blank(select("op").value);
    input("value2").disabled = !between() && blank(select("op2").value);
    input("value2").required = between();
    input("value").placeholder = between() ? t("最小值") : "";
    input("value2").placeholder = between() ? t("最大值") : t("可选");
    form.querySelector("output")!.textContent = between() ? t("包含上下限，可输入数字、日期或百分比。")
      : t("首行为标题。等于或不等于时，可用 * 匹配任意文本，? 匹配单个字符。");
  }
  function load() {
    const current = before.ref === range.toString() ? sheet.autoFilter.getFilter(Number(column.value)) : undefined;
    const [op, value, op2, value2] = isCustomFilter(current?.operator) ? current!.value : [];
    const bounds = current?.operator === "custom-and" && op === "greaterThanOrEqual" && op2 === "lessThanOrEqual"
      && !!value && !!value2 && Number(value) <= Number(value2);
    const a = decodeClause(op, value), b = decodeClause(op2, value2);
    select("op").value = bounds ? "between" : a.op;
    input("value").value = a.text;
    select("op2").value = b.op;
    input("value2").value = b.text;
    join.value = current?.operator === "custom-or" ? "custom-or" : "custom-and";
    update();
  }
  select("op").onchange = select("op2").onchange = update;
  column.onchange = load;
  load();
  show(() => {
    const ci = Number(column.value);
    const ref = range.toString();
    const filters = before.ref === ref ? (before.filters ?? []).filter((item) => item.ci !== ci) : [];
    const value: string[] = [];
    if (between()) {
      const a = numericInput(input("value").value), b = numericInput(input("value2").value);
      if (a === undefined || b === undefined || b < a) return t("请检查条件值及上下限。");
      value.push("greaterThanOrEqual", String(a), "lessThanOrEqual", String(b));
    } else {
      for (const suffix of ["", "2"]) {
        const op = select("op" + suffix).value;
        const raw = input("value" + suffix).value;
        if (blank(op)) value.push(op === "blank" ? "equal" : "notEqual", "");
        else if (!raw) continue;
        else if (textFilters[op]) {
          const [operator, prefix, tail] = textFilters[op];
          value.push(operator, prefix + raw.replace(/[~*?]/g, "~$&") + tail);
        } else {
          const number = numericInput(raw);
          value.push(op, number !== undefined && (op !== "equal" && op !== "notEqual" || /[%/]|^\d{4}-/.test(raw)) ? String(number) : raw);
        }
      }
    }
    if (!value.length) return t("请输入有效的条件。");
    if (before.ref && before.ref !== ref && !window.confirm(t("将替换当前工作表的筛选区域，是否继续？"))) return false;
    filters.push({ ci, operator: between() ? "custom-and" : join.value, value });
    const after = { ref, filters, sort: before.ref === ref ? before.sort : undefined };
    ws.history.do({
      do() { sheet.restoreFilter(after); ws.afterChange(); },
      undo() { sheet.restoreFilter(before); ws.afterChange(); },
    });
  });
}

export function openValidation(ws: Workspace, range: CellRange) {
  const sheet = ws.sheet();
  const current = validationAt(sheet.dataValidations, range.sri, range.sci);
  const { form, input, select, show } = dataDialog(ws, t("数据验证"), range, `
    <label>${t("允许")}<select name="type">
      <option value="none">${t("任何值")}</option><option value="whole">${t("整数")}</option>
      <option value="decimal">${t("小数")}</option><option value="list">${t("序列")}</option>
      <option value="date">${t("日期")}</option><option value="textLength">${t("文本长度")}</option>
      <option value="custom">${t("自定义")}</option>
    </select></label>
    <label>${t("条件")}<select name="operator"><option value="between">${t("介于")}</option>
      <option value="notBetween">${t("未介于")}</option>${comparisons()}</select></label>
    <label><span></span><input name="first" autocomplete="off"></label>
    <label>${t("最大值")}<input name="second" autocomplete="off"></label>
    <label><input type="checkbox" name="blank" checked>${t("忽略空值")}</label>
    <label><input type="checkbox" name="dropdown" checked>${t("显示单元格下拉箭头")}</label>
    <output></output>
    <details class="ho-validation-messages">
      <summary>${t("输入提示和出错警告")}</summary>
      <label><input type="checkbox" name="showPrompt">${t("选中单元格时显示提示")}</label>
      <label>${t("提示标题")}<input name="promptTitle" maxlength="32"></label>
      <label>${t("提示内容")}<textarea name="prompt" maxlength="255" rows="2"></textarea></label>
      <label>${t("无效数据")}<select name="errorStyle">
        <option value="stop">${t("停止")}</option><option value="warning">${t("警告")}</option>
        <option value="information">${t("信息")}</option><option value="off">${t("不显示警告")}</option>
      </select></label>
      <label>${t("错误标题")}<input name="errorTitle" maxlength="32"></label>
      <label>${t("错误消息")}<textarea name="error" maxlength="225" rows="2"></textarea></label>
    </details>`);
  const type = select("type");
  const operator = select("operator");
  const first = input("first");
  const second = input("second");
  const blank = input("blank");
  const messages = form.querySelector("details")!;
  const style = select("errorStyle");
  const messageKeys = ["promptTitle", "prompt", "errorTitle", "error"];
  const enabled = (value?: string) => value === "1" || value === "true";
  const two = () => operator.value === "between" || operator.value === "notBetween";
  const numeric = () => !["none", "custom", "list"].includes(type.value);
  if (current) {
    type.value = current.attributes.type;
    if (!type.value) type.value = "none";
    operator.value = current.attributes.operator ?? "between";
    const attrs = current.attributes;
    blank.checked = enabled(attrs.allowBlank);
    input("dropdown").checked = !enabled(attrs.showDropDown);
    input("showPrompt").checked = enabled(attrs.showInputMessage);
    style.value = ["0", "false"].includes(attrs.showErrorMessage) ? "off" : attrs.errorStyle ?? "stop";
    for (const key of messageKeys) input(key).value = attrs[key] ?? "";
    const display = (text: string) => type.value === "date" && text && Number.isFinite(Number(text))
      ? formulaBarDateText(Number(text)) : text;
    const source = validationFormula(current, range.sri, range.sci, sheet.name) ?? "";
    first.value = type.value === "list" ? (source.startsWith('"') ? source.slice(1, -1).replaceAll('""', '"') : "=" + source)
      : display(source);
    second.value = display(current.formula2 ? validationFormula(current, range.sri, range.sci, sheet.name, current.formula2) ?? "" : "");
  }
  function update() {
    const active = type.value !== "none";
    operator.parentElement!.hidden = !numeric();
    first.parentElement!.hidden = !active;
    second.parentElement!.hidden = !(numeric() && two());
    blank.parentElement!.hidden = !active;
    input("dropdown").parentElement!.hidden = type.value !== "list";
    messages.hidden = !active;
    for (const key of ["promptTitle", "prompt"]) input(key).parentElement!.hidden = !input("showPrompt").checked;
    for (const key of ["errorTitle", "error"]) input(key).parentElement!.hidden = style.value === "off";
    first.required = active;
    second.required = numeric() && two();
    first.previousElementSibling!.textContent = type.value === "list" ? t("来源")
      : type.value === "custom" ? t("公式") : two() ? t("最小值") : t("值");
    form.querySelector("output")!.textContent = type.value === "list" ? t("用逗号分隔选项，或输入单行或单列的引用，例如 =$A$1:$A$5。")
      : type.value === "custom" ? t("以选区左上角为基准，公式结果为 TRUE 时允许输入。")
      : type.value === "date" ? t("日期格式示例：2026-01-31")
      : active ? "" : t("选择“任何值”将清除选区内的数据验证规则。");
  }
  type.onchange = () => { first.value = second.value = ""; update(); };
  operator.onchange = style.onchange = input("showPrompt").onchange = update;
  update();
  show(() => {
    let rule: DataValidation | undefined;
    if (type.value !== "none") {
      const attributes: Record<string, string> = {
        type: type.value, allowBlank: blank.checked ? "1" : "0",
        showInputMessage: input("showPrompt").checked ? "1" : "0",
        showErrorMessage: style.value === "off" ? "0" : "1",
        errorStyle: style.value === "off" ? current?.attributes.errorStyle ?? "stop" : style.value,
      };
      if (type.value === "list" && !input("dropdown").checked) attributes.showDropDown = "1";
      for (const key of messageKeys) {
        if (input(key).value) attributes[key] = input(key).value;
      }
      const raw = first.value.trim();
      if (!raw) return t("请输入有效的条件。");
      rule = { attributes };
      if (type.value === "list") {
        if (raw.startsWith("=")) {
          rule.formula1 = raw.slice(1);
          if (!validationOptions(ws.workbook, sheet, rule.formula1).length) return t("请选择包含选项的单行或单列区域。");
        } else {
          const entries = raw.split(/[,，]/).map((text) => text.trim()).filter(Boolean);
          const source = entries.join(",");
          if (!source || source.length > 255) return t("序列需要 1 至 255 个字符，较长的列表请使用区域引用。");
          rule.formula1 = '"' + source.replaceAll('"', '""') + '"';
        }
      } else if (type.value === "custom") {
        if (!isSupportedValidationFormula(raw)) return t("公式无效或包含暂不支持的函数。");
        rule.formula1 = raw.replace(/^=/, "");
      } else {
        const a = numericInput(raw);
        const b = two() ? numericInput(second.value) : undefined;
        if (a === undefined || (two() && (b === undefined || b < a))) return t("请检查条件值及上下限。");
        if (type.value === "textLength" && [a, b].some((n) => n !== undefined && (n < 0 || !Number.isInteger(n)))) {
          return t("文本长度应为非负整数。");
        }
        attributes.operator = operator.value;
        rule.formula1 = String(a);
        if (b !== undefined) rule.formula2 = String(b);
      }
    }
    const before = sheet.dataValidations;
    const after = replaceValidation(before, range, rule);
    ws.history.do({
      do() { sheet.dataValidations = after; ws.afterChange(); },
      undo() { sheet.dataValidations = before; ws.afterChange(); },
    });
  });
}
