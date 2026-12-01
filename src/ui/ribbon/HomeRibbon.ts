import { CURRENCY_FORMATS, NUMBER_FORMATS } from "../../model/NumberFormat";
import { CELL_STYLE_PRESETS, TABLE_STYLE_PRESETS } from "../../model/HomeStyles";
import { borderIcon, borderItem } from "./BorderIcon";
import { colorPaletteMarkup } from "./ColorPalette";
import { fontSelectMarkup } from "./Fonts";
import { noteMarkMenuMarkup } from "./MarkPalette";
import { overflowRibbonMarkup } from "./RibbonOverflow";
import { RibbonIcons as icons, ribbonButton as iconButton } from "./RibbonIcons";

export const FONT_SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];

const divider = '<span class="ho-sheet-split" aria-hidden="true"></span>';

export function homeRibbonMarkup(): string {
  return overflowRibbonMarkup("home", `
        ${group("剪贴板", `
          <div class="ho-home-paste ho-sheet-drop">
            ${command("paste", "粘贴", icons.paste, "ho-home-large")}
            <button class="ho-home-paste-options" type="button" data-drop-toggle title="粘贴选项">${icons.chevron}</button>
            <div class="ho-sheet-border-menu">
              ${item("paste-values", "粘贴值")}
              ${item("paste-formulas", "粘贴公式")}
              ${item("paste-format", "粘贴格式")}
              ${item("paste-transpose", "转置粘贴")}
              ${item("paste-text", "从系统剪贴板粘贴")}
            </div>
          </div>
          <div class="ho-home-stack">
            ${command("cut", "剪切", icons.cut)}
            ${command("copy", "复制", icons.copy)}
            ${command("paintformat", "格式刷", icons.paint)}
          </div>
        `, "ho-home-horizontal")}
        ${group("字体", `
          ${row(`
            <select data-select="font" aria-label="字体">${fontSelectMarkup()}</select>
            <select data-select="size" aria-label="字号">${FONT_SIZES.map((size) => `<option value="${size}">${size}</option>`).join("")}</select>
            ${iconButton("font-grow", "增大字号", icons.fontGrow)}
            ${iconButton("font-shrink", "减小字号", icons.fontShrink)}
          `)}
          ${row(`
            ${iconButton("bold", "加粗", icons.bold)}
            ${iconButton("italic", "倾斜", icons.italic)}
            ${iconButton("underline", "下划线", icons.underline)}
            ${menu("下划线选项", "", item("underline-single", "单下划线") + item("underline-double", "双下划线") + item("underline-none", "取消下划线"), "icon")}
            ${divider}
            ${menu("边框", borderIcon("all"), [
              ["bottom", "下框线"], ["top", "上框线"], ["left", "左框线"], ["right", "右框线"],
              ["none", "无框线"], ["all", "所有框线"], ["outside", "外侧框线"], ["inside", "内部框线"],
            ].map(([mode, label]) => borderItem(mode as Parameters<typeof borderItem>[0], label)).join(""), "icon")}
            ${colorMenu("fill", "填充颜色", icons.fill)}
            ${colorMenu("color", "字体颜色", icons.color)}
            ${iconButton("strike", "删除线", icons.strike)}
          `)}
        `, "ho-sheet-font")}
        ${group("对齐方式", `
          ${row(`
            ${iconButton("valign-top", "顶端对齐", icons.valignTop)}
            ${iconButton("valign-middle", "垂直居中", icons.valignMiddle)}
            ${iconButton("valign-bottom", "底端对齐", icons.valignBottom)}
            ${divider}
            ${menu("文字方向", icons.textDirection, [
              ["rotate-0", "横排文字"], ["rotate-45", "逆时针旋转 45°"], ["rotate--45", "顺时针旋转 45°"],
              ["rotate-90", "向上旋转 90°"], ["rotate--90", "向下旋转 90°"], ["rotate-vertical", "竖排文字"],
            ].map(([act, label]) => item(act, label)).join(""), "icon")}
            ${command("textwrap", "自动换行", icons.wrap)}
          `)}
          ${row(`
            ${iconButton("align-left", "左对齐", icons.alignLeft)}
            ${iconButton("align-center", "居中", icons.alignCenter)}
            ${iconButton("align-right", "右对齐", icons.alignRight)}
            ${divider}
            ${iconButton("indent-less", "减少缩进", icons.indentLess)}
            ${iconButton("indent-more", "增加缩进", icons.indentMore)}
            ${splitMenu("merge-center", "合并后居中", icons.merge, item("merge-center", "合并后居中") + item("merge-across", "跨列合并") + item("merge", "合并单元格") + item("unmerge", "取消合并单元格"))}
          `)}
        `)}
        ${group("数字", `
          ${row(`<select data-select="numfmt" aria-label="数字格式">
            ${NUMBER_FORMATS.map((format) => `<option value="${escapeAttr(format.code)}">${format.label}</option>`).join("")}
            <option value="__custom__" hidden>自定义</option>
          </select>`)}
          ${row(`
            ${menu("会计数字格式", icons.currency, CURRENCY_FORMATS.map((format) => `<button type="button" data-numfmt="${escapeAttr(format.code)}">${format.label}</button>`).join(""), "icon")}
            ${iconButton("num-percent", "百分比样式", icons.percent)}
            ${iconButton("num-comma", "千位分隔样式", icons.comma)}
            ${divider}
            ${iconButton("dec-more", "增加小数位数", icons.decMore)}
            ${iconButton("dec-less", "减少小数位数", icons.decLess)}
          `)}
        `, "ho-sheet-number")}
        ${group("样式", `
          ${menu("条件格式", icons.conditionalFormat, [
            ["condition-greaterThan", "大于…"], ["condition-lessThan", "小于…"], ["condition-between", "介于…"],
            ["condition-equal", "等于…"], ["condition-text", "文本包含…"], ["condition-duplicate", "重复值"],
            ["condition-clear-selection", "清除选区规则"], ["condition-clear-all", "清除整张表的规则"],
          ].map(([act, label]) => item(act, label)).join(""), "large")}
          ${menu("套用表格格式", icons.tableFormat, TABLE_STYLE_PRESETS.map((style) => `<button type="button" data-act="table-${style.id}" class="ho-home-table-style" style="--style-bg:${style.header};--style-fg:#fff">${style.label}</button>`).join(""), "large")}
          <div class="ho-home-style-gallery" aria-label="单元格样式">
            ${CELL_STYLE_PRESETS.map((style) => `<button type="button" data-act="style-${style.id}" style="--style-bg:${style.style.bgcolor};--style-fg:${style.style.color}">${style.label}</button>`).join("")}
          </div>
        `, "ho-home-horizontal")}
        ${group("单元格", `
          ${menu("插入", icons.insertCells, item("insert-row", "插入工作表行") + item("insert-column", "插入工作表列") + item("insert-sheet", "插入工作表") + item("append-row", "在下方追加行"), "large")}
          ${menu("删除", icons.deleteCells, item("delete-row", "删除工作表行") + item("delete-column", "删除工作表列") + item("delete-sheet", "删除工作表…"), "large")}
          ${menu("格式", icons.cellFormat, [
            ["row-height", "行高…"], ["autofit-row", "自动调整行高"], ["column-width", "列宽…"], ["autofit-column", "自动调整列宽"],
            ["rename-sheet", "重命名工作表…"], ["freeze", "冻结或取消冻结窗格"],
          ].map(([act, label]) => item(act, label)).join(""), "large")}
        `, "ho-home-horizontal")}
        ${group("编辑", `
          <div class="ho-home-stack">
            ${splitMenu("autosum-SUM", "自动求和", icons.sigma, ["SUM", "AVERAGE", "COUNT", "MAX", "MIN"].map((fn, index) => item(`autosum-${fn}`, ["求和", "平均值", "计数", "最大值", "最小值"][index])).join(""))}
            ${menu("填充", icons.fillDown, [
              ["fill-down", "向下填充"], ["fill-right", "向右填充"], ["fill-up", "向上填充"], ["fill-left", "向左填充"], ["fill-series", "填充序列"],
            ].map(([act, label]) => item(act, label)).join(""))}
            ${menu("清除", icons.clear, item("clear-all", "清除全部") + item("clear-formats", "清除格式") + item("clear-contents", "清除内容") + item("clear-notes", "清除批注和注释"))}
          </div>
          ${menu("排序和筛选", icons.sortFilter, item("sort-asc", "升序") + item("sort-desc", "降序") + item("autofilter", "筛选") + item("filter-clear", "清除筛选条件") + item("filter-reapply", "重新应用"), "large")}
          ${menu("查找和选择", icons.find, item("find", "查找…") + item("replace", "替换…") + item("go-to", "定位到单元格…") + item("select-formulas", "选择公式") + item("select-constants", "选择常量") + item("select-blanks", "选择空值"), "large")}
        `, "ho-home-horizontal")}
        ${group("加载项", command("add-ins", "内置加载项", icons.addIns, "ho-home-large"), "ho-home-horizontal")}
  `);
}

export function toolsRibbonMarkup(): string {
  return `<div class="ho-sheet-ribbon-tools">
    ${group("图片与备注", row(
      command("insert-image", "插入浮动图片", icons.image) + command("delete-image", "删除选中图片", icons.imageOff) +
      `<div class="ho-sheet-drop"><button type="button" class="ho-home-menu-toggle" data-drop-toggle data-mark-toggle="note-mark" title="备注和标记">${icons.note}<span>备注和标记</span>${icons.chevron}</button>${noteMarkMenuMarkup()}</div>`,
    ))}
  </div>`;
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
    <button type="button" data-drop-toggle aria-label="${label}选项" aria-expanded="false">${icons.chevron}</button>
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
