import { t } from "../../i18n/locale";
import type { BorderMode } from "../../edit/FormatAction";
import { BORDER_LINES, BORDER_LINE_NAMES, BORDER_TOOLS, borderLine, type BorderLine, type BorderTool } from "../../model/BorderLines";
import { colorPaletteMarkup } from "./ColorPalette";
import { RibbonIcons, ribbonOutline } from "./RibbonIcons";

const OUTLINE = "M4 4H20V20H4Z";
const INNER = "M12 4v16M4 12h16";
const TOP = "M4 4h16";
const BOTTOM = "M4 20h16";
const EDGES: Record<BorderMode, string> = {
  all: OUTLINE + INNER,
  outside: OUTLINE,
  inside: INNER,
  none: "",
  top: TOP,
  bottom: BOTTOM,
  left: "M4 4v16",
  right: "M20 4v16",
  thickOutside: OUTLINE,
  doubleBottom: "M4 18.5h16M4 21h16",
  thickBottom: BOTTOM,
  topBottom: TOP + BOTTOM,
  topThickBottom: BOTTOM,
  topDoubleBottom: TOP + "M4 18.5h16M4 21h16",
};

export const BORDER_LABELS: Record<BorderMode, string> = {
  top: "上框线", right: "右框线", bottom: "下框线", left: "左框线", none: "无框线",
  all: "所有框线", outside: "外侧框线", inside: "内部框线", thickOutside: "粗外框线",
  doubleBottom: "双底框线", thickBottom: "粗底框线", topBottom: "上下框线",
  topThickBottom: "上框线和粗下框线", topDoubleBottom: "上框线和双下框线",
};

const presetGroups: BorderMode[][] = [
  ["bottom", "top", "left", "right"],
  ["none", "all", "outside", "inside", "thickOutside"],
  ["doubleBottom", "thickBottom", "topBottom", "topThickBottom", "topDoubleBottom"],
];

const toolIcons: Record<BorderTool, string> = {
  draw: ribbonOutline('<path d="M13 5H4v15h15v-8m-8 1 2 2 8-8-2-2-8 8zm0 0-1 4 3-2"/>'),
  grid: ribbonOutline('<path d="M13 5H4v15h15v-8M4 12h5m2-7v5m0 8v2m3-8 2 2 6-6-2-2-6 6zm0 0-1 4 3-2"/>'),
  erase: ribbonOutline('<path d="m4 14 9-10 7 6-9 10H9zm8 5h8M7 11l7 6"/>'),
};

export function borderIcon(mode: BorderMode): string {
  const guides = mode === "all" ? "" : '<path d="' + OUTLINE + INNER + '" stroke-width="1.15" stroke-dasharray="0.6 2.5" opacity=".55"/>';
  const thick = mode === "thickOutside" || mode === "thickBottom" || mode === "topThickBottom";
  const edges = EDGES[mode] ? `<path d="${EDGES[mode]}" stroke-width="${thick ? 3 : 1.6}"/>` : "";
  const heading = mode === "topThickBottom" ? `<path d="${TOP}"/>` : "";
  return ribbonOutline(guides + edges + heading, "ho-sheet-border-icon");
}

export function borderLineSample(line: BorderLine): string {
  const { width, dash } = borderLine(line);
  const lines = line === "double" ? "M2 4h32M2 7h32" : "M2 5.5h32";
  return `<svg viewBox="0 0 36 11" aria-hidden="true" class="ho-sheet-border-sample">
    <path d="${lines}" fill="none" stroke="currentColor" stroke-width="${width}"${dash ? ` stroke-dasharray="${dash.join(" ")}"` : ""}/>
  </svg>`;
}

export function borderDropdownMarkup(): string {
  const presets = presetGroups.map((group) => group.map((mode) =>
    `<button type="button" data-border="${mode}">${borderIcon(mode)}<span>${t(BORDER_LABELS[mode])}</span></button>`).join("")).join("<hr>");
  const tools = (Object.keys(BORDER_TOOLS) as BorderTool[]).map((tool) =>
    `<button type="button" data-act="border-${tool}" aria-pressed="false">${toolIcons[tool]}<span>${t(BORDER_TOOLS[tool])}</span></button>`).join("");
  return `<div class="ho-sheet-drop ho-home-split ho-sheet-border-control">
    <button type="button" class="ho-home-icon" data-act="border-repeat" aria-label="${t("应用所有框线")}" title="${t("应用所有框线")}">${borderIcon("all")}</button>
    <button type="button" data-drop-toggle title="${t("边框选项")}" aria-label="${t("边框选项")}" aria-expanded="false">${RibbonIcons.chevron}</button>
    <div class="ho-sheet-border-menu ho-sheet-border-options" data-border-menu>
      ${presets}<hr>
      ${tools}
      <button type="button" data-border-section="color" aria-expanded="false" aria-controls="ho-border-colors">
        <span class="ho-sheet-border-color-sample" data-border-swatch></span><span>${t("线条颜色")}</span><span class="ho-sheet-border-arrow" aria-hidden="true">›</span>
      </button>
      <button type="button" data-border-section="line" aria-expanded="false" aria-controls="ho-border-lines">
        <span data-border-line-sample>${borderLineSample("thin")}</span><span>${t("线型")}</span><span class="ho-sheet-border-arrow" aria-hidden="true">›</span>
      </button>
      <hr>
      <button type="button" data-act="border-more">${borderIcon("all")}<span>${t("更多边框…")}</span></button>
    </div>
    <div id="ho-border-colors" class="ho-sheet-border-flyout" data-border-panel="color" role="group" aria-label="${t("线条颜色")}" hidden>
      ${colorPaletteMarkup("border")}
    </div>
    <div id="ho-border-lines" class="ho-sheet-border-flyout" data-border-panel="line" role="group" aria-label="${t("线型")}" hidden>
      <div class="ho-sheet-border-lines">${BORDER_LINE_NAMES.map((line) =>
        `<button type="button" data-border-line="${line}">${borderLineSample(line)}<span>${t(BORDER_LINES[line].label)}</span></button>`).join("")}</div>
    </div>
  </div>`;
}
