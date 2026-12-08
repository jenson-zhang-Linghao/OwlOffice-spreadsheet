import { t } from "../../i18n/locale";
import type { BorderPattern, BorderPosition } from "../../edit/ApplyBorderCommand";
import { BORDER_LINE_NAMES, borderLine } from "../../model/BorderLines";
import type { CellRange } from "../../model/CellRange";
import type { BorderSide } from "../../model/CellStyle";
import type { Sheet } from "../../model/Sheet";
import { visibleBorder } from "../../render/MergeBorder";
import { normalizeHex } from "../ribbon/ColorPalette";

const positions: Array<{ id: BorderPosition; label: string; points: [number, number, number, number] }> = [
  { id: "top", label: "上", points: [16, 12, 136, 12] },
  { id: "bottom", label: "下", points: [16, 76, 136, 76] },
  { id: "left", label: "左", points: [16, 12, 16, 76] },
  { id: "right", label: "右", points: [136, 12, 136, 76] },
  { id: "horizontal", label: "内横", points: [16, 44, 136, 44] },
  { id: "vertical", label: "内竖", points: [76, 12, 76, 76] },
  { id: "diagonalDown", label: "左上到右下", points: [16, 12, 136, 76] },
  { id: "diagonalUp", label: "左下到右上", points: [16, 76, 136, 12] },
];
const exterior = ["top", "bottom", "left", "right"] as const;
const interior = ["horizontal", "vertical"] as const;

export function borderPanelMarkup(): string {
  return `
    <div class="ho-sheet-border-form-controls">
      <label>${t("线型")}<select name="borderLine">${BORDER_LINE_NAMES.map((line) =>
        `<option value="${line}">${t(borderLine(line).label)}</option>`).join("")}</select></label>
      <label>${t("颜色")}<input type="color" name="borderColor" aria-label="${t("边框颜色")}"></label>
    </div>
    <div class="ho-sheet-border-presets" role="group" aria-label="${t("边框预设")}">
      <button type="button" data-border-preset="none">${t("无")}</button>
      <button type="button" data-border-preset="outside">${t("外侧")}</button>
      <button type="button" data-border-preset="inside">${t("内部")}</button>
    </div>
    <svg class="ho-sheet-border-preview" viewBox="0 0 152 88" role="img" aria-label="${t("边框预览")}">
      <rect x="16" y="12" width="120" height="64" fill="#fff" stroke="#d5e1da" stroke-dasharray="2 2"/>
      <g data-border-preview-lines></g>
    </svg>
    <div class="ho-sheet-border-positions" role="group" aria-label="${t("边框位置")}">
      ${positions.map(({ id, label }) => `<button type="button" data-border-position="${id}" aria-pressed="false">${t(label)}</button>`).join("")}
    </div>`;
}

export function setupBorderPanel(
  form: HTMLFormElement, sheet: Sheet, range: CellRange, initialStroke: BorderSide,
): BorderPattern {
  const { sri, sci, eri, eci } = range;
  const anchor = visibleBorder(sheet, sri, sci);
  const opposite = visibleBorder(sheet, eri, eci);
  const merge = sheet.merges.getFirstIncludes(sri, sci);
  const middleRow = (merge?.eri ?? sri) + 1;
  const middleColumn = (merge?.eci ?? sci) + 1;
  const hasHorizontal = middleRow <= eri;
  const hasVertical = middleColumn <= eci;
  const view: BorderPattern = {
    top: anchor?.top ?? visibleBorder(sheet, sri - 1, sci)?.bottom,
    left: anchor?.left ?? visibleBorder(sheet, sri, sci - 1)?.right,
    bottom: opposite?.bottom ?? visibleBorder(sheet, eri + 1, eci)?.top,
    right: opposite?.right ?? visibleBorder(sheet, eri, eci + 1)?.left,
    horizontal: hasHorizontal ? anchor?.bottom ?? visibleBorder(sheet, middleRow, sci)?.top : undefined,
    vertical: hasVertical ? anchor?.right ?? visibleBorder(sheet, sri, middleColumn)?.left : undefined,
    diagonalDown: anchor?.diagonal?.down ? anchor.diagonal.stroke : undefined,
    diagonalUp: anchor?.diagonal?.up ? anchor.diagonal.stroke : undefined,
  };
  const changes: BorderPattern = {};
  const line = form.querySelector<HTMLSelectElement>('[name="borderLine"]')!;
  const color = form.querySelector<HTMLInputElement>('[name="borderColor"]')!;
  line.value = initialStroke[0];
  color.value = initialStroke[1];
  const buttons = form.querySelectorAll<HTMLButtonElement>("[data-border-position]");
  const presets = form.querySelectorAll<HTMLButtonElement>("[data-border-preset]");
  const preview = form.querySelector("[data-border-preview-lines]")!;
  const current = (): BorderSide => [line.value, color.value];
  const available = (id: BorderPosition) => id === "horizontal" ? hasHorizontal : id === "vertical" ? hasVertical : true;
  const refresh = () => {
    for (const button of buttons) {
      const id = button.dataset.borderPosition as BorderPosition;
      button.disabled = !available(id);
      button.setAttribute("aria-pressed", String(!!view[id]));
    }
    preview.replaceChildren(...positions.flatMap(({ id, points }) => view[id] ? lines(points, view[id]!) : []));
  };
  const set = (id: BorderPosition, value: BorderSide | null) => {
    changes[id] = value;
    view[id] = value;
    if (!value) return;
    const other = id === "diagonalDown" ? "diagonalUp" : id === "diagonalUp" ? "diagonalDown" : undefined;
    if (other && view[other]) {
      view[other] = value;
      if (changes[other]) changes[other] = value;
    }
  };
  for (const button of buttons) {
    const id = button.dataset.borderPosition as BorderPosition;
    button.addEventListener("click", () => {
      const stroke = current();
      const old = view[id];
      set(id, old?.[0] === stroke[0] && normalizeHex(old[1]) === stroke[1] ? null : stroke);
      refresh();
    });
  }
  for (const preset of presets) {
    const action = preset.dataset.borderPreset;
    preset.disabled = action === "inside" && !hasHorizontal && !hasVertical;
    preset.addEventListener("click", () => {
      const ids = action === "outside" ? exterior : action === "inside" ? interior : positions.map(({ id }) => id);
      const stroke = action === "none" ? null : current();
      for (const id of ids) if (available(id)) set(id, stroke);
      refresh();
    });
  }
  refresh();
  return changes;
}

function lines([x1, y1, x2, y2]: [number, number, number, number], [style, color]: BorderSide): SVGLineElement[] {
  const { width, dash } = borderLine(style);
  const length = Math.hypot(x2 - x1, y2 - y1);
  const nx = (y2 - y1) / length;
  const ny = (x1 - x2) / length;
  return (style === "double" ? [-1, 1] : [0]).map((offset) => {
    const line = document.createElementNS("http://www.w3.org/2000/svg", "line");
    line.setAttribute("x1", String(x1 + nx * offset));
    line.setAttribute("x2", String(x2 + nx * offset));
    line.setAttribute("y1", String(y1 + ny * offset));
    line.setAttribute("y2", String(y2 + ny * offset));
    line.setAttribute("stroke", color);
    line.setAttribute("stroke-width", String(width));
    if (dash) line.setAttribute("stroke-dasharray", dash.join(" "));
    return line;
  });
}
