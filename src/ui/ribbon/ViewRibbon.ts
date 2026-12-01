import type { FormatState } from "../workspace/Workspace";
import { RibbonIcons, ribbonOutline } from "./RibbonIcons";
import { overflowRibbonMarkup } from "./RibbonOverflow";

const fitIcon = ribbonOutline('<path d="M8 4H4v4m12-4h4v4m-4 12h4v-4m-12 4H4v-4"/><rect x="8" y="8" width="8" height="8" rx="1"/>');

export function viewRibbonMarkup(): string {
  return overflowRibbonMarkup("view", `
    ${group("显示", `
      <div class="ho-sheet-view-checks">
        <label><input type="checkbox" data-page-field="showGridLines"> 网格线</label>
        <label><input type="checkbox" data-page-field="showHeadings"> 标题</label>
        <label><input type="checkbox" data-view-field="formulaBar"> 编辑栏</label>
      </div>
    `)}
    ${group("缩放", `
      ${command("zoom", "缩放", RibbonIcons.find)}
      ${command("zoom-reset", "缩放至 100%", RibbonIcons.percent)}
      ${command("zoom-selection", "缩放到所选比例", fitIcon)}
    `)}
    ${group("窗口", `
      <div class="ho-sheet-drop">
        <button type="button" class="ho-home-menu-toggle ho-home-large" data-drop-toggle title="冻结窗格" aria-expanded="false">
          ${RibbonIcons.freeze}<span>冻结窗格</span>${RibbonIcons.chevron}
        </button>
        <div class="ho-sheet-border-menu">
          <button type="button" data-act="view-freeze-panes">冻结窗格</button>
          <button type="button" data-act="view-freeze-top">冻结首行</button>
          <button type="button" data-act="view-freeze-first">冻结首列</button>
        </div>
      </div>
    `)}
  `);
}

export function syncViewRibbon(host: HTMLElement, state: FormatState): void {
  const panel = host.querySelector(".ho-sheet-ribbon-view");
  if (!panel) return;
  panel.querySelector<HTMLInputElement>("[data-view-field=formulaBar]")!.checked = state.formulaBarVisible ?? true;
  panel.querySelector<HTMLInputElement>("[data-page-field=showGridLines]")!.checked = state.pageLayout?.showGridLines ?? true;
  panel.querySelector<HTMLInputElement>("[data-page-field=showHeadings]")!.checked = state.pageLayout?.showHeadings ?? true;
  const freeze = panel.querySelector<HTMLButtonElement>("[data-act=view-freeze-panes]")!;
  freeze.textContent = state.freeze ? "取消冻结窗格" : "冻结窗格";
}

function group(label: string, content: string): string {
  return `<section class="ho-sheet-group" aria-label="${label}"><div class="ho-sheet-group-body ho-home-horizontal">${content}</div></section>`;
}

function command(action: string, label: string, icon: string): string {
  return `<button type="button" class="ho-home-command ho-home-large" data-act="view-${action}" title="${label}">${icon}<span>${label}</span></button>`;
}
