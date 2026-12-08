import { t } from "../../i18n/locale";
import { MARGIN_PRESETS, PAGE_FONTS, PAGE_PALETTES, PAGE_THEMES, PAPERS, marginPreset, type PageLayout } from "../../model/PageLayout";
import { RibbonIcons, ribbonOutline } from "./RibbonIcons";
import { overflowRibbonMarkup } from "./RibbonOverflow";

const layoutIcons = {
  theme: ribbonOutline('<rect x="3.5" y="3.5" width="17" height="17" rx="1.5"/><path d="m6 13 3-6 3 6m-4.8-2.5h3.6M6 17h2m3 0h2m3 0h2"/>'),
  margin: ribbonOutline('<rect x="4" y="3.5" width="16" height="17" rx="1.5"/><path d="M8 4v16m8-16v16M4 8h16M4 16h16"/>'),
  orient: ribbonOutline('<path d="M4 12V4h9l3 3v4M7 11h13v9H7z"/>'),
  size: ribbonOutline('<path d="M8 6h8l3 3v12H8zM4 7v13m-1-13h2m-2 13h2M8 3h11m-11-1v2m11-2v2"/>'),
  area: ribbonOutline('<path d="M8 3H4v4m12-4h4v4m-4 14h4v-4M8 21H4v-4M8 8h8v8H8z"/>'),
  breaks: ribbonOutline('<path d="M4 4v5h16V4M4 20v-5h16v5M4 12h3m3 0h4m3 0h3"/>'),
  titles: ribbonOutline('<rect x="3.5" y="4" width="17" height="16" rx="1.5"/><path d="M3.5 9h17m-17 6h17M9 4v16"/>'),
  setup: ribbonOutline('<rect x="4" y="3.5" width="16" height="17" rx="1.5"/><path d="M8 8h8m-8 4h8m-8 4h8m-5-9v2m2 2v2m-2 2v2"/>'),
};

export function layoutRibbonMarkup(): string {
  return overflowRibbonMarkup("layout", `
    ${group(t("主题"), `
      ${menu(t("主题"), layoutIcons.theme, PAGE_THEMES.map(({ palette, label }) => item("theme", palette, t(label))).join(""), true)}
      <div class="ho-sheet-layout-stack">
        ${menu(t("颜色"), RibbonIcons.conditionalFormat, PAGE_PALETTES.map(({ id, label, colors }) => item("palette", id, t(label), colors)).join(""))}
        ${menu(t("字体"), RibbonIcons.textA, PAGE_FONTS.map((name) => item("font", name, t(name))).join(""))}
      </div>
    `)}
    ${group(t("页面设置"), `
      ${menu(t("页边距"), layoutIcons.margin, MARGIN_PRESETS.map(({ id, label }) => item("margin", id, t(label))).join("")
        + item("margin", "custom", t("自定义页边距…")), true)}
      ${menu(t("方向"), layoutIcons.orient, item("orientation", "portrait", t("纵向")) + item("orientation", "landscape", t("横向")), true)}
      ${menu(t("大小"), layoutIcons.size, PAPERS.map(({ id }) => item("paper", id, id)).join(""), true)}
      ${menu(t("打印区域"), layoutIcons.area, item("area", "set", t("将选区设为打印区域"))
        + item("area", "add", t("将选区添加到打印区域")) + item("area", "clear", t("取消打印区域")), true)}
      ${menu(t("分页符"), layoutIcons.breaks, item("break", "row", t("在选中行之前插入"))
        + item("break", "column", t("在选中列之前插入")) + item("break", "remove", t("移除当前位置的分页符"))
        + item("break", "reset", t("重置全部分页符")), true)}
      ${menu(t("背景"), RibbonIcons.image, item("background", "set", t("选择本地背景图片…"))
        + item("background", "clear", t("移除背景")), true)}
      ${command("layout-setup/titles", t("打印标题"), layoutIcons.titles)}
      ${command("layout-setup/general", t("页面设置"), layoutIcons.setup)}
      ${command("print", t("打印预览"), RibbonIcons.print)}
    `)}
    ${group(t("缩放以适合"), `<div class="ho-sheet-layout-stack ho-sheet-layout-fit">
      ${fitField("fitWidth", t("宽度"))}
      ${fitField("fitHeight", t("高度"))}
    </div>`)}
    ${group(t("工作表选项"), `
      ${viewOptions(t("网格线"), "showGridLines", "printGridLines")}
      ${viewOptions(t("标题"), "showHeadings", "printHeadings")}
    `)}
  `);
}

export function syncLayoutRibbon(host: HTMLElement, layout: PageLayout): void {
  const selections: Record<string, string> = {
    theme: PAGE_THEMES.find(({ palette, font }) => palette === layout.palette && font === layout.font)?.palette ?? "",
    palette: layout.palette, font: layout.font, margin: marginPreset(layout), orientation: layout.orientation, paper: layout.paper,
  };
  for (const item of host.querySelectorAll<HTMLElement>("[data-layout-choice]")) {
    const option = item.dataset.layoutChoice!;
    const kind = option.slice(0, option.indexOf("/"));
    const selected = option === `${kind}/${selections[kind]}`;
    item.classList.toggle("is-on", selected);
    if (kind in selections) item.setAttribute("aria-pressed", String(selected));
  }
  for (const key of ["fitWidth", "fitHeight"] as const) {
    const field = host.querySelector<HTMLSelectElement>(`[data-page-field=${key}]`)!;
    const value = String(layout[key]);
    if (!Array.from(field.options).some((option) => option.value === value)) field.add(new Option(value, value));
    field.value = value;
  }
  for (const key of ["showGridLines", "printGridLines", "showHeadings", "printHeadings"] as const) {
    host.querySelector<HTMLInputElement>(`[data-page-field=${key}]`)!.checked = layout[key];
  }
  host.querySelector<HTMLButtonElement>('[data-act="layout-area/clear"]')!.disabled = layout.printAreas.length === 0;
  host.querySelector<HTMLButtonElement>('[data-act="layout-break/reset"]')!.disabled = !layout.rowBreaks.length && !layout.columnBreaks.length;
  host.querySelector<HTMLButtonElement>('[data-act="layout-background/clear"]')!.disabled = !layout.background;
}

function group(label: string, content: string): string {
  return `<section class="ho-sheet-group" aria-label="${label}"><div class="ho-sheet-group-body ho-home-horizontal">${content}</div></section>`;
}

function command(action: string, label: string, icon: string): string {
  return `<button type="button" data-act="${action}" title="${label}" class="ho-home-command ho-home-large">${icon}<span>${label}</span></button>`;
}

function menu(label: string, icon: string, options: string, large = false): string {
  return `<div class="ho-sheet-drop">
    <button type="button" data-drop-toggle class="ho-home-menu-toggle${large ? " ho-home-large" : ""}" title="${label}" aria-expanded="false">
      ${icon}<span>${label}</span>${RibbonIcons.chevron}
    </button>
    <div class="ho-sheet-border-menu">${options}</div>
  </div>`;
}

function item(kind: string, value: string, label: string, colors?: readonly string[]): string {
  const choice = `${kind}/${value}`;
  const swatches = colors?.map((color) => `<span style="background:${color}"></span>`).join("");
  return `<button type="button" data-act="layout-${choice}" data-layout-choice="${choice}">
    ${label}${swatches ? `<span class="ho-sheet-layout-swatches" aria-hidden="true">${swatches}</span>` : ""}
  </button>`;
}

function fitField(key: "fitWidth" | "fitHeight", label: string): string {
  return `<label>${label}<select data-page-field="${key}">
    <option value="0">${t("自动")}</option>
    ${Array.from({ length: 10 }, (_, index) => `<option value="${index + 1}">${t("{0} 页", index + 1)}</option>`).join("")}
  </select></label>`;
}

function viewOptions(title: string, show: string, print: string): string {
  return `<div class="ho-sheet-layout-checks" role="group" aria-label="${title}">
    <span>${title}</span>
    <label><input type="checkbox" aria-label="${t("查看{0}", title)}" data-page-field="${show}"> ${t("查看")}</label>
    <label><input type="checkbox" aria-label="${t("打印{0}", title)}" data-page-field="${print}"> ${t("打印")}</label>
  </div>`;
}
