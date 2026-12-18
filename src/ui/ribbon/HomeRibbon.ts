import { t } from "../../i18n/locale";
import { CURRENCY_FORMATS, NUMBER_FORMATS } from "../../model/NumberFormat";
import { CELL_STYLE_PRESETS, TABLE_STYLE_PRESETS } from "../../model/HomeStyles";
import { borderDropdownMarkup } from "./BorderIcon";
import { colorPaletteMarkup } from "./ColorPalette";
import { fontSelectMarkup } from "./Fonts";
import { overflowRibbonMarkup } from "./RibbonOverflow";
import { RibbonIcons as icons, ribbonButton as iconButton } from "./RibbonIcons";

export const FONT_SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];

const divider = '<span class="ho-sheet-split" aria-hidden="true"></span>';

export function homeRibbonMarkup(): string {
  return overflowRibbonMarkup("home", `
        ${group(t("剪贴板"), `
          <div class="ho-home-paste ho-sheet-drop">
            ${command("paste", t("粘贴"), icons.paste, "ho-home-large")}
            <button class="ho-home-paste-options" type="button" data-drop-toggle title="${t("粘贴选项")}">${icons.chevron}</button>
            <div class="ho-sheet-border-menu">
              ${item("paste-values", t("粘贴值"))}
              ${item("paste-formulas", t("粘贴公式"))}
              ${item("paste-format", t("粘贴格式"))}
              ${item("paste-transpose", t("转置粘贴"))}
              ${item("paste-text", t("从系统剪贴板粘贴"))}
            </div>
          </div>
          <div class="ho-home-stack">
            ${command("cut", t("剪切"), icons.cut)}
            ${command("copy", t("复制"), icons.copy)}
            ${command("paintformat", t("格式刷"), icons.paint)}
          </div>
        `, "ho-home-horizontal")}
        ${group(t("字体"), `
          ${row(`
            <select data-select="font" aria-label="${t("字体")}">${fontSelectMarkup()}</select>
            <select data-select="size" aria-label="${t("字号")}">${FONT_SIZES.map((size) => `<option value="${size}">${size}</option>`).join("")}</select>
            ${iconButton("font-grow", t("增大字号"), icons.fontGrow)}
            ${iconButton("font-shrink", t("减小字号"), icons.fontShrink)}
          `)}
          ${row(`
            ${iconButton("bold", t("加粗"), icons.bold)}
            ${iconButton("italic", t("倾斜"), icons.italic)}
            ${iconButton("underline", t("下划线"), icons.underline)}
            ${menu(t("下划线选项"), "", item("underline-single", t("单下划线")) + item("underline-double", t("双下划线")) + item("underline-none", t("取消下划线")), "icon")}
            ${divider}
            ${borderDropdownMarkup()}
            ${colorMenu("fill", t("填充颜色"), icons.fill)}
            ${colorMenu("color", t("字体颜色"), icons.color)}
            ${iconButton("strike", t("删除线"), icons.strike)}
          `)}
        `, "ho-sheet-font")}
        ${group(t("对齐方式"), `
          ${row(`
            ${iconButton("valign-top", t("顶端对齐"), icons.valignTop)}
            ${iconButton("valign-middle", t("垂直居中"), icons.valignMiddle)}
            ${iconButton("valign-bottom", t("底端对齐"), icons.valignBottom)}
            ${divider}
            ${menu(t("文字方向"), icons.textDirection, [
              ["rotate-0", t("横排文字")], ["rotate-45", t("逆时针旋转 45°")], ["rotate--45", t("顺时针旋转 45°")],
              ["rotate-90", t("向上旋转 90°")], ["rotate--90", t("向下旋转 90°")], ["rotate-vertical", t("竖排文字")],
            ].map(([act, label]) => item(act, label)).join(""), "icon")}
            ${command("textwrap", t("自动换行"), icons.wrap)}
          `)}
          ${row(`
            ${iconButton("align-left", t("左对齐"), icons.alignLeft)}
            ${iconButton("align-center", t("居中"), icons.alignCenter)}
            ${iconButton("align-right", t("右对齐"), icons.alignRight)}
            ${divider}
            ${iconButton("indent-less", t("减少缩进"), icons.indentLess)}
            ${iconButton("indent-more", t("增加缩进"), icons.indentMore)}
            ${splitMenu("merge-center", t("合并后居中"), icons.merge, item("merge-center", t("合并后居中")) + item("merge-across", t("跨列合并")) + item("merge", t("合并单元格")) + item("unmerge", t("取消合并单元格")))}
          `)}
        `)}
        ${group(t("数字"), `
          ${row(`<select data-select="numfmt" aria-label="${t("数字格式")}">
            ${NUMBER_FORMATS.map((format) => `<option value="${escapeAttr(format.code)}">${t(format.label)}</option>`).join("")}
            <option value="__custom__" hidden>${t("自定义")}</option>
          </select>`)}
          ${row(`
            ${menu(t("会计数字格式"), icons.currency, CURRENCY_FORMATS.map((format) => `<button type="button" data-numfmt="${escapeAttr(format.code)}">${t(format.label)}</button>`).join(""), "icon")}
            ${iconButton("num-percent", t("百分比样式"), icons.percent)}
            ${iconButton("num-comma", t("千位分隔样式"), icons.comma)}
            ${divider}
            ${iconButton("dec-more", t("增加小数位数"), icons.decMore)}
            ${iconButton("dec-less", t("减少小数位数"), icons.decLess)}
          `)}
        `, "ho-sheet-number")}
        ${group(t("样式"), `
          ${menu(t("条件格式"), icons.conditionalFormat, [
            ["condition-greaterThan", t("大于…")], ["condition-lessThan", t("小于…")], ["condition-between", t("介于…")],
            ["condition-equal", t("等于…")], ["condition-text", t("文本包含…")], ["condition-duplicate", t("重复值")],
            ["condition-color-scale", t("红黄绿色阶")],
            ["condition-new", t("新建规则…")], ["condition-manage", t("管理规则…")],
            ["condition-clear-selection", t("清除选区规则")], ["condition-clear-all", t("清除整张表的规则")],
          ].map(([act, label]) => item(act, label)).join(""), "large")}
          ${menu(t("套用表格格式"), icons.tableFormat, TABLE_STYLE_PRESETS.map((style) => `<button type="button" data-act="table-${style.id}" class="ho-home-table-style" style="--style-bg:${style.header};--style-fg:#fff">${t(style.label)}</button>`).join(""), "large")}
          <div class="ho-home-style-gallery" aria-label="${t("单元格样式")}">
            ${CELL_STYLE_PRESETS.map((style) => `<button type="button" data-act="style-${style.id}" style="--style-bg:${style.style.bgcolor};--style-fg:${style.style.color}">${t(style.label)}</button>`).join("")}
          </div>
        `, "ho-home-horizontal")}
        ${group(t("单元格"), `
          ${menu(t("插入"), icons.insertCells, item("insert-row", t("插入工作表行")) + item("insert-column", t("插入工作表列")) + item("insert-sheet", t("插入工作表")) + item("append-row", t("在下方追加行")), "large")}
          ${menu(t("删除"), icons.deleteCells, item("delete-row", t("删除工作表行")) + item("delete-column", t("删除工作表列")) + item("delete-sheet", t("删除工作表…")), "large")}
          ${menu(t("格式"), icons.cellFormat, [
            ["row-height", t("行高…")], ["autofit-row", t("自动调整行高")], ["column-width", t("列宽…")], ["autofit-column", t("自动调整列宽")],
            ["rename-sheet", t("重命名工作表…")], ["freeze", t("冻结或取消冻结窗格")],
          ].map(([act, label]) => item(act, label)).join(""), "large")}
        `, "ho-home-horizontal")}
        ${group(t("编辑"), `
          <div class="ho-home-stack">
            ${splitMenu("autosum-SUM", t("自动求和"), icons.sigma, ["SUM", "AVERAGE", "COUNT", "MAX", "MIN"].map((fn, index) => item(`autosum-${fn}`, [t("求和"), t("平均值"), t("计数"), t("最大值"), t("最小值")][index])).join(""))}
            ${menu(t("填充"), icons.fillDown, [
              ["fill-down", t("向下填充")], ["fill-right", t("向右填充")], ["fill-up", t("向上填充")], ["fill-left", t("向左填充")], ["fill-series", t("填充序列")],
            ].map(([act, label]) => item(act, label)).join(""))}
            ${menu(t("清除"), icons.clear, item("clear-all", t("清除全部")) + item("clear-formats", t("清除格式")) + item("clear-contents", t("清除内容")) + item("clear-notes", t("清除批注和注释")))}
          </div>
          ${menu(t("排序和筛选"), icons.sortFilter, item("sort-asc", t("升序")) + item("sort-desc", t("降序")) + item("autofilter", t("筛选")) + item("filter-clear", t("清除筛选条件")) + item("filter-reapply", t("重新应用")), "large")}
          ${menu(t("查找和选择"), icons.find, item("find", t("查找…")) + item("replace", t("替换…")) + item("go-to", t("定位到单元格…")) + item("select-formulas", t("选择公式")) + item("select-constants", t("选择常量")) + item("select-blanks", t("选择空值")), "large")}
        `, "ho-home-horizontal")}
        ${group(t("加载项"), command("add-ins", t("内置加载项"), icons.addIns, "ho-home-large"), "ho-home-horizontal")}
  `);
}

function group(label: string, body: string, classes = ""): string {
  return `<section class="ho-sheet-group" aria-label="${label}"><div class="ho-sheet-group-body ${classes}">${body}</div><span>${label}</span></section>`;
}

function row(body: string): string {
  return `<div class="ho-sheet-row">${body}</div>`;
}

function item(act: string, label: string): string {
  return `<button type="button" data-act="${act}">${label}</button>`;
}

function command(act: string, label: string, icon: string, classes = ""): string {
  return `<button type="button" data-act="${act}" title="${label}" class="ho-home-command ${classes}">${icon}<span>${label}</span></button>`;
}

function menu(label: string, icon: string, items: string, size: "icon" | "large" | "normal" = "normal"): string {
  return `<div class="ho-sheet-drop">
    <button type="button" data-drop-toggle aria-label="${label}" title="${label}" aria-expanded="false" class="ho-home-menu-toggle ho-home-${size}">
      ${icon}${size === "icon" ? "" : `<span>${label}</span>`}${icons.chevron}
    </button>
    <div class="ho-sheet-border-menu">${items}</div>
  </div>`;
}

function splitMenu(act: string, label: string, icon: string, items: string): string {
  return `<div class="ho-sheet-drop ho-home-split">
    ${command(act, label, icon)}
    <button type="button" data-drop-toggle aria-label="${t("{0}选项", label)}" aria-expanded="false">${icons.chevron}</button>
    <div class="ho-sheet-border-menu">${items}</div>
  </div>`;
}

function colorMenu(kind: "color" | "fill", label: string, icon: string): string {
  return `<div class="ho-sheet-drop">
    <button type="button" data-drop-toggle title="${label}" class="ho-home-color">${icon}</button>
    ${colorPaletteMarkup(kind)}
  </div>`;
}

function escapeAttr(value: string): string {
  return value.replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;");
}
