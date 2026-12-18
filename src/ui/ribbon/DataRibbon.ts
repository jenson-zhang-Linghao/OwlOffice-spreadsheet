import { t } from "../../i18n/locale";
import { RibbonIcons, ribbonOutline } from "./RibbonIcons";
import { overflowRibbonMarkup } from "./RibbonOverflow";

export function dataRibbonMarkup(): string {
  const button = (name: string, label: string, icon: string, small = false) =>
    `<button type="button" class="ho-home-command${small ? "" : " ho-home-large"}" data-act="data-${name}" title="${label}">${icon}<span>${label}</span></button>`;
  const group = (label: string, body: string) =>
    `<section class="ho-sheet-group" aria-label="${label}"><div class="ho-sheet-group-body ho-home-horizontal">${body}</div></section>`;
  return overflowRibbonMarkup("data", group(t("排序和筛选"), `
    <div class="ho-home-stack">
      ${button("asc", t("升序"), ribbonOutline('<path d="M6 20V4m-4 4 4-4 4 4m2-2h3m-3 6h6m-6 6h9"/>'), true)}
      ${button("desc", t("降序"), ribbonOutline('<path d="M6 4v16m-4-4 4 4 4-4m2-10h9m-9 6h6m-6 6h3"/>'), true)}
    </div>
    ${button("sort", t("排序"), ribbonOutline('<rect x="3" y="3" width="18" height="18" rx="1"/><path d="M8 17V7m-3 3 3-3 3 3m5-3v10m-3-3 3 3 3-3"/>'))}
    ${button("filter", t("筛选"), RibbonIcons.filter)}
    <div class="ho-home-stack">
      ${button("clear", t("清除筛选条件"), ribbonOutline('<path d="M3 4h18l-8 9v5l-4 2v-7zM16 15l5 5m0-5-5 5"/>'), true)}
      ${button("reapply", t("重新应用"), ribbonOutline('<path d="M20 11a8 8 0 1 1-3-5l3 3m0-6v6h-6"/>'), true)}
    </div>
    ${button("custom", t("条件筛选"), RibbonIcons.sortFilter)}
  `) + group(t("数据工具"), `
    ${button("split", t("分列"), ribbonOutline('<path d="M3 4h18v16H3zM3 10h18M3 15h18"/><path d="M12 2v20" stroke-dasharray="2 2"/>'))}
    ${button("dedupe", t("删除重复项"), ribbonOutline('<path d="M3 4h17v7M3 4v16h8M3 9h17M3 14h8M9 4v16"/><path d="m14 14 7 7m0-7-7 7" stroke="#c2423b"/>'))}
    ${button("validation", t("数据验证"), ribbonOutline('<rect x="3" y="3" width="18" height="18" rx="2"/><path d="m6 9 2 2 4-5m1 7 5 5m0-5-5 5"/>'))}
  `));
}
