import { DEFAULT_STYLE, styleFontCss, type Align, type CellStyle } from "../model/CellStyle";
import { CELL_PAD } from "../shared/constants";
import type { Draw } from "./Draw";
import { cellLineHeight, wrapLines } from "./textLayout";

export function paintCellText(
  draw: Draw,
  text: string,
  x: number,
  y: number,
  width: number,
  height: number,
  style: CellStyle,
  align: Align,
): void {
  if (width <= 2 || height <= 2) return;
  draw.save();
  draw.clipRect(x + 1, y + 1, width - 2, height - 2);
  draw.setFont(styleFontCss(style));
  const angle = typeof style.rotation === "number" ? style.rotation : 0;
  const vertical = style.rotation === "vertical";
  const isRotated = angle !== 0;
  if (isRotated) {
    draw.translate(x + width / 2, y + height / 2);
    draw.rotate(-angle * Math.PI / 180);
    x = -width / 2;
    y = -height / 2;
  }

  const indent = (style.indent ?? 0) * 9;
  const pad = CELL_PAD + indent;
  const valign = style.valign ?? "middle";
  const tx = isRotated || align === "center" ? x + width / 2 : align === "right" ? x + width - pad : x + pad;
  const lineH = cellLineHeight(style);
  const lines = vertical
    ? Array.from(text.replace(/[\r\n]/g, ""))
    : wrapLines(draw, text, Math.max(1, width - pad * 2), !!style.textwrap);
  const firstY = valign === "top"
    ? y + CELL_PAD + lineH / 2
    : valign === "bottom"
      ? y + height - CELL_PAD - (lines.length - 0.5) * lineH
      : y + height / 2 - ((lines.length - 1) * lineH) / 2;
  const color = style.color ?? DEFAULT_STYLE.color;
  const textAlign = isRotated ? "center" : align;
  for (const [index, line] of lines.entries()) {
    const ty = firstY + index * lineH;
    draw.fillText(line, tx, ty, color, textAlign, "middle");
    if (style.underline || style.strike) {
      const textWidth = draw.measureText(line);
      const left = textAlign === "center" ? tx - textWidth / 2 : textAlign === "right" ? tx - textWidth : tx;
      const underlineY = ty + lineH * 0.35;
      if (style.underline) draw.line(left, underlineY, left + textWidth, underlineY, color);
      if (style.underline === "double") draw.line(left, underlineY + 2, left + textWidth, underlineY + 2, color);
      if (style.strike) draw.line(left, ty, left + textWidth, ty, color);
    }
  }
  draw.restore();
}
