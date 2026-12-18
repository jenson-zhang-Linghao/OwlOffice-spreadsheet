import { isSupportedValidationFormula } from "../../edit/dataValidation";
import { t } from "../../i18n/locale";
import { CellRange } from "../../model/CellRange";
import { DEFAULT_COLOR_SCALE, parseHomeRange, type ConditionalRule } from "../../model/HomeStyles";
import type { Workspace } from "../workspace/Workspace";
import { dataDialog } from "./DataDialog";

type Kind = ConditionalRule["kind"];
const defaultFill = "#fce0e4";
const defaultColor = "#992037";

export function openRuleManager(ws: Workspace, create: boolean) {
  const sheet = ws.sheet();
  const before = sheet.conditionalRules;
  const rules = before.slice();
  const ranges = ws.selection.ranges().map(range => range.clone());
  const labels: Record<Kind, string> = {
    greaterThan: t("大于"), lessThan: t("小于"), equal: t("等于"), between: t("介于"),
    text: t("文本包含"), duplicate: t("重复值"), expression: t("使用公式"), colorScale: t("色阶"), native: t("其他 Excel 规则"),
  };
  const { form, input, select, show } = dataDialog(ws, t("条件格式规则管理器"), ranges[0], `
    <div class="ho-rule-tools">
      <select name="scope" aria-label="${t("显示规则")}">
        <option value="sheet">${t("当前工作表")}</option>
        <option value="selection">${t("当前选区")}</option>
      </select>
      <button type="button" data-rule="new">${t("新建规则")}</button>
      <button type="button" data-rule="delete">${t("删除")}</button>
      <button type="button" data-rule="up" title="${t("上移")}" aria-label="${t("上移")}">↑</button>
      <button type="button" data-rule="down" title="${t("下移")}" aria-label="${t("下移")}">↓</button>
    </div>
    <div class="ho-rule-list"></div>
    <div class="ho-rule-fields">
      <label>${t("适用于")}<input name="ref" spellcheck="false"></label>
      <label>${t("规则类型")}<select name="kind">${Object.entries(labels).filter(([key]) => key !== "native")
        .map(([key, label]) => `<option value="${key}">${label}</option>`).join("")}</select></label>
      <label><span></span><input name="first" autocomplete="off"></label>
      <label>${t("最大值")}<input name="second"></label>
      <label>${t("填充颜色")}<input type="color" name="fill"></label>
      <label>${t("字体颜色")}<input type="color" name="color"></label>
      <label><input type="checkbox" name="stop">${t("如果为真则停止")}</label>
      <output></output>
    </div>`);
  form.classList.add("ho-rule-manager");
  const fields = form.querySelector<HTMLElement>(".ho-rule-fields")!;
  const list = form.querySelector<HTMLElement>(".ho-rule-list")!;
  const error = form.querySelector<HTMLElement>("[role=alert]")!;
  const scope = select("scope");
  const kind = select("kind");
  const first = input("first"), second = input("second");
  const button = (id: string) => form.querySelector<HTMLButtonElement>(`[data-rule="${id}"]`)!;
  let active = 0;
  let dirty = false;
  let edited = false;

  function visible(i: number): boolean {
    return scope.value === "sheet" || ranges.some(range => range.intersects(CellRange.valueOf(rules[i].ref)));
  }

  function updateFields() {
    const type = kind.value;
    const scale = type === "colorScale";
    first.parentElement!.hidden = scale || type === "duplicate";
    first.previousElementSibling!.textContent = type === "expression" ? t("使用公式")
      : type === "text" ? t("文本包含") : type === "between" ? t("最小值") : t("数值");
    second.parentElement!.hidden = type !== "between";
    for (const name of ["fill", "color", "stop"]) input(name).parentElement!.hidden = scale;
    fields.querySelector("output")!.textContent = type === "expression" ? t("公式相对于应用区域左上角，例如 =$B2>100。")
      : scale ? t("保留已有色阶，新建时使用红黄绿色阶。") : "";
  }

  function describe(row: HTMLElement, item: ConditionalRule, i: number) {
    const preview = row.querySelector("span")!;
    preview.removeAttribute("style");
    if (item.stops) preview.style.background = `linear-gradient(90deg,${item.stops.map(stop => stop.color).join(",")})`;
    else if (item.kind !== "native") {
      const simple = item.kind !== "expression" && !item.native;
      preview.style.backgroundColor = item.fill ?? (simple ? defaultFill : "");
      preview.style.color = item.color ?? (simple ? defaultColor : "");
    }
    const description = row.querySelector<HTMLElement>("span + span")!;
    const detail = item.kind === "between" ? `${item.first} – ${item.second}` : item.first ?? (item.kind === "native" ? item.native?.type : "");
    description.textContent = `${i + 1}. ${labels[item.kind]} ${detail ?? ""}`;
    description.title = description.textContent;
    row.querySelector("code")!.textContent = item.ref;
  }

  function render() {
    error.textContent = "";
    edited = false;
    const indices = rules.map((_, i) => i).filter(visible);
    if (!indices.includes(active)) active = indices[0] ?? -1;
    const rule = rules[active];
    list.replaceChildren();
    if (!rule) list.textContent = t("没有适用的规则");
    for (const i of indices) {
      const item = rules[i];
      const row = document.createElement("button");
      row.type = "button";
      row.dataset.index = String(i);
      row.setAttribute("aria-pressed", String(i === active));
      row.innerHTML = "<span>Aa</span><span></span><code></code>";
      describe(row, item, i);
      row.onclick = () => {
        if (i === active || !flush()) return;
        active = i;
        render();
      };
      list.append(row);
    }
    const selected = list.querySelector<HTMLElement>('[aria-pressed="true"]');
    if (selected) list.scrollTop = selected.offsetTop - list.clientHeight / 2;
    button("delete").disabled = !rule;
    button("up").disabled = active <= 0 || scope.value !== "sheet";
    button("down").disabled = !rule || active === rules.length - 1 || scope.value !== "sheet";
    fields.hidden = !rule || rule.kind === "native";
    if (fields.hidden) return;
    input("ref").value = rule.ref;
    kind.value = rule.kind;
    first.value = (rule.kind === "expression" ? "=" : "") + (rule.first ?? "");
    second.value = String(rule.second ?? "");
    input("stop").checked = !!rule.stopIfTrue;
    input("fill").value = rule.fill ?? defaultFill;
    input("color").value = rule.color ?? defaultColor;
    updateFields();
  }

  function invalid(message: string, field: HTMLInputElement) {
    error.textContent = message;
    field.focus();
    return false;
  }

  function flush(): boolean {
    if (!edited || fields.hidden) return true;
    const old = rules[active];
    const ref = input("ref").value.trim().toUpperCase();
    const range = /^\$?[A-Z]{1,3}\$?\d+(:\$?[A-Z]{1,3}\$?\d+)?$/.test(ref) && parseHomeRange(ref.replaceAll("$", ""));
    if (!range) return invalid(t("请输入当前工作表内的区域，例如 A1:D9。"), input("ref"));
    const type = kind.value as Kind;
    const next: ConditionalRule = { kind: type, ref: range.toString() };
    const same = type === old.kind;
    if (same && old.native) next.native = old.native;
    if (type === "colorScale") next.stops = old.stops ?? DEFAULT_COLOR_SCALE;
    else {
      if (input("stop").checked) next.stopIfTrue = true;
      for (const key of ["fill", "color"] as const) {
        const value = input(key).value;
        const fallback = key === "fill" ? defaultFill : defaultColor;
        if (!same || old[key] || (!old.native && type !== "expression") || value !== fallback) next[key] = value;
      }
      const raw = first.value.trim();
      if (type === "expression") {
        next.first = raw.replace(/^=/, "");
        if (!next.first || (next.first !== old.first && !isSupportedValidationFormula(next.first))) {
          return invalid(t("公式无效或包含暂不支持的函数。"), first);
        }
      } else if (type === "text") {
        if (!raw) return invalid(t("请输入有效的条件。"), first);
        next.first = first.value;
      } else if (type === "duplicate") {
        if (old.scope && next.ref === old.ref) next.scope = old.scope;
      } else {
        if (!raw || !Number.isFinite(Number(raw))) return invalid(t("请输入有效数字。"), first);
        next.first = Number(raw);
        if (type === "between") {
          next.second = Number(second.value);
          if (!second.value.trim() || !Number.isFinite(next.second)) return invalid(t("请输入有效数字。"), second);
          if (next.second < next.first) return invalid(t("最大值不能小于最小值。"), second);
        }
      }
    }
    rules[active] = next;
    dirty = true;
    return true;
  }

  function add() {
    if (!flush()) return;
    rules.unshift({ ref: ranges[0].toString(), kind: "greaterThan", first: 0, fill: defaultFill, color: defaultColor });
    dirty = true;
    active = 0;
    render();
    first.select();
  }

  fields.oninput = fields.onchange = () => {
    edited = true;
    const type = kind.value as Kind;
    const row = list.querySelector<HTMLElement>('[aria-pressed="true"]');
    if (!row || fields.hidden) return;
    describe(row, {
      kind: type, ref: input("ref").value, color: input("color").value, fill: input("fill").value,
      first: type === "duplicate" || type === "colorScale" ? undefined : first.value,
      second: type === "between" ? Number(second.value) : undefined,
      stops: type === "colorScale" ? rules[active].stops ?? DEFAULT_COLOR_SCALE : undefined,
    }, active);
  };
  kind.onchange = () => {
    if (kind.value === "expression") first.value = "=";
    else if (kind.value === "text") first.value = "";
    else if (!Number.isFinite(Number(first.value))) first.value = "0";
    updateFields();
  };
  scope.onchange = () => {
    if (!flush()) {
      scope.value = scope.value === "sheet" ? "selection" : "sheet";
      return;
    }
    render();
  };
  button("new").onclick = add;
  button("delete").onclick = () => {
    rules.splice(active, 1);
    dirty = true;
    active = Math.min(active, rules.length - 1);
    render();
  };
  for (const [id, delta] of [["up", -1], ["down", 1]] as const) {
    button(id).onclick = () => {
      if (!flush()) return;
      const target = active + delta;
      [rules[active], rules[target]] = [rules[target], rules[active]];
      active = target;
      dirty = true;
      render();
    };
  }
  if (create) add();
  else render();
  show(() => {
    if (!flush()) return false;
    if (!dirty) return;
    if (sheet.conditionalRules !== before) return t("规则已更改，请重新打开管理器。");
    ws.history.do({
      do() { sheet.conditionalRules = rules; ws.afterChange(); },
      undo() { sheet.conditionalRules = before; ws.afterChange(); },
    });
  });
}
