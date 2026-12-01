import { FORMULA_ITEMS, formulasInGroup, type FormulaItem } from "../../formula/FormulaInsert";
import { RibbonIcons, ribbonOutline } from "./RibbonIcons";
import { overflowRibbonMarkup } from "./RibbonOverflow";

const star = ribbonOutline('<path d="m12 3 2.8 5.7 6.2 1-4.5 4.4 1.1 6.2-5.6-3-5.6 3 1.1-6.2L3 9.7l6.2-1z"/>');
const calculator = ribbonOutline('<rect x="5" y="3" width="14" height="18" rx="2"/><path d="M8 7h8m-8 4h1m3 0h1m2 0h1m-8 4h1m3 0h1m2 0h1m-8 3h1m3 0h1m2 0h1"/>');
const worksheetCalc = ribbonOutline('<rect x="3.5" y="4" width="17" height="16" rx="1.5"/><path d="M4 9h16M9 9v11m5-11v4m2 2h2m-1-1v2m-2 2h4"/>');
const show = ribbonOutline('<path d="M3 12s3-5 9-5 9 5 9 5-3 5-9 5-9-5-9-5Z"/><circle cx="12" cy="12" r="2.5"/>');
const autoSum = [["SUM", "求和"], ["AVERAGE", "平均值"], ["COUNT", "计数"], ["MAX", "最大值"], ["MIN", "最小值"]];

export function formulaRibbonMarkup(): string {
  return overflowRibbonMarkup("formula", `
    ${group("函数库", `
      ${command("formula-insert", "插入函数", RibbonIcons.fx)}
      <div class="ho-sheet-drop ho-sheet-formula-sum">
        ${command("autosum-SUM", "自动求和", RibbonIcons.sigma)}
        <button type="button" class="ho-sheet-formula-sum-options" data-drop-toggle aria-label="自动求和选项" aria-expanded="false">${RibbonIcons.chevron}</button>
        <div class="ho-sheet-border-menu">
          ${autoSum.map(([name, label]) => `<button type="button" data-act="autosum-${name}">${label}</button>`).join("")}
        </div>
      </div>
      ${category("最近使用", star, "", { recent: true })}
      ${category("财务", RibbonIcons.currency, items(formulasInGroup("财务")))}
      ${category("逻辑", RibbonIcons.logic, items(formulasInGroup("逻辑")))}
      ${category("文本", RibbonIcons.textA, items(formulasInGroup("文本")))}
      ${category("日期和时间", RibbonIcons.date, items(formulasInGroup("日期")), { caption: "日期和<br>时间" })}
      ${category("查找和引用", RibbonIcons.lookup, items(formulasInGroup("查找")), { caption: "查找和<br>引用" })}
      ${category("数学和三角函数", RibbonIcons.math, items(formulasInGroup("数学")), { caption: "数学和<br>三角函数" })}
      ${category("其他函数", RibbonIcons.more, `
        <div class="ho-sheet-formula-group-label">统计</div>
        ${items(formulasInGroup("统计"))}
      `)}
    `)}
    ${group("公式审核", command("formula-show", "显示公式", show))}
    ${group("计算", `
      <div class="ho-home-stack">
        ${command("formula-calculate-now", "立即计算", calculator, false)}
        ${command("formula-calculate-sheet", "计算工作表", worksheetCalc, false)}
      </div>
    `)}
  `);
}

export function syncFormulaRibbon(host: HTMLElement, recent: readonly string[], showFormulas: boolean): void {
  const panel = host.querySelector(".ho-sheet-ribbon-formula");
  if (!panel) return;
  const menu = panel.querySelector<HTMLElement>("[data-recent-functions]")!;
  const signature = recent.join(",");
  if (menu.dataset.functions !== signature) {
    menu.dataset.functions = signature;
    menu.innerHTML = items(recent.flatMap((name) => FORMULA_ITEMS.find((item) => item.name === name) ?? []));
    menu.parentElement!.querySelector<HTMLButtonElement>("[data-drop-toggle]")!.disabled = menu.children.length === 0;
  }
  const showButton = panel.querySelector<HTMLButtonElement>("[data-act=formula-show]")!;
  showButton.classList.toggle("is-on", showFormulas);
  showButton.setAttribute("aria-pressed", String(showFormulas));
}

function group(label: string, content: string): string {
  return `<section class="ho-sheet-group" aria-label="${label}"><div class="ho-sheet-group-body ho-home-horizontal">${content}</div></section>`;
}

function command(action: string, label: string, icon: string, large = true): string {
  return `<button type="button" class="ho-home-command${large ? " ho-home-large" : ""}" data-act="${action}" title="${label}">${icon}<span>${label}</span></button>`;
}

function category(label: string, icon: string, contents: string, { caption = label, recent = false }: { caption?: string; recent?: boolean } = {}): string {
  return `<div class="ho-sheet-drop ho-sheet-function-category">
    <button type="button" class="ho-home-menu-toggle ho-home-large" data-drop-toggle aria-expanded="false" title="${label}"${recent ? " disabled" : ""}>
      ${icon}<span>${caption}</span>${RibbonIcons.chevron}
    </button>
    <div class="ho-sheet-border-menu ho-sheet-function-menu"${recent ? " data-recent-functions" : ""}>${contents}</div>
  </div>`;
}

function items(list: FormulaItem[]): string {
  return list.map(({ name, label }) =>
    `<button type="button" data-formula="${name}" title="${label}"><strong>${name}</strong><span>${label}</span></button>`).join("");
}
