import { t } from "../../i18n/locale";
import { CHART_TYPES, type ChartKind } from "../../model/SheetChart";
import { RibbonIcons, ribbonOutline } from "./RibbonIcons";
import { overflowRibbonMarkup } from "./RibbonOverflow";

const chartIcons: Record<ChartKind, string> = {
  column: ribbonOutline('<path d="M4 4v16h17M7 17v-5h3v5m3 0V8h3v9m3 0V5h2v12"/>'),
  bar: ribbonOutline('<path d="M4 4v16h17M7 5h12v3H7m0 2h8v3H7m0 2h5v3H7"/>'),
  line: ribbonOutline('<path d="M4 4v16h17M7 15l4-5 4 2 5-7"/><circle cx="11" cy="10" r="1"/><circle cx="15" cy="12" r="1"/>'),
  area: ribbonOutline('<path d="M4 4v16h17M7 17v-3l4-5 4 3 5-6v11z" fill="currentColor" fill-opacity=".18"/>'),
  pie: ribbonOutline('<path d="M12 4v8h8a8 8 0 1 1-8-8zm3-1v6h6a7 7 0 0 0-6-6z"/>'),
  doughnut: ribbonOutline('<path d="M20 12a8 8 0 1 1-8-8v4a4 4 0 1 0 4 4zm-5-9v5a4 4 0 0 1 1 1h5a8 8 0 0 0-6-6z"/>'),
  scatter: ribbonOutline('<path d="M4 4v16h17"/><circle cx="8" cy="15" r="1"/><circle cx="12" cy="11" r="1"/><circle cx="16" cy="13" r="1"/><circle cx="19" cy="6" r="1"/>'),
  bubble: ribbonOutline('<path d="M3 3v18h18"/><circle cx="9" cy="14" r="3"/><circle cx="16" cy="8" r="5"/><circle cx="19" cy="17" r="1.5"/>'),
  combo: ribbonOutline('<path d="M3 4v16h18M6 17v-5h3v5m3 0V9h3v8m3 0v-7h3v7M5 9l7-5 5 2 4-3"/>'),
  radar: ribbonOutline('<path d="m12 3 9 7-3 10H6L3 10zM12 3v10l9-3m-9 3 6 7m-6-7-6 7m6-7-9-3"/>'),
};

export function insertRibbonMarkup(): string {
  const primaryCharts = CHART_TYPES.slice(0, 5).map(({ id, label }) => command(`insert-chart-${id}`, t(label), chartIcons[id])).join("");
  const secondaryCharts = CHART_TYPES.slice(5).map(({ id, label }) => command(`insert-chart-${id}`, t(label), chartIcons[id])).join("");
  return overflowRibbonMarkup("insert", `
    ${group(t("表格"), command("table-green", t("表格"), RibbonIcons.tableFormat, true))}
    ${group(t("插图"), command("insert-image", t("图片"), RibbonIcons.image, true))}
    ${group(t("图表"), `
      ${command("insert-chart-recommended", t("推荐的图表"), chartIcons.column, true)}
      <div class="ho-sheet-insert-chart-types">
        <div class="ho-sheet-row">${primaryCharts}</div>
        <div class="ho-sheet-row">${secondaryCharts}</div>
      </div>
    `)}
    ${group(t("图表操作"), `
      ${command("edit-chart", t("编辑图表"), RibbonIcons.paint, true)}
      ${command("delete-chart", t("删除图表"), RibbonIcons.deleteCells, true)}
    `)}
    ${group(t("批注和公式"), command("edit-note", t("备注"), RibbonIcons.note, true)
      + command("show-formula-tab", t("公式"), RibbonIcons.fx, true))}
  `);
}

function group(label: string, body: string): string {
  return `<section class="ho-sheet-group" aria-label="${label}"><div class="ho-sheet-group-body ho-home-horizontal">${body}</div></section>`;
}

function command(action: string, label: string, icon: string, large = false): string {
  return `<button type="button" data-act="${action}" title="${label}" class="ho-home-command${large ? " ho-home-large" : ""}">${icon}<span>${label}</span></button>`;
}
