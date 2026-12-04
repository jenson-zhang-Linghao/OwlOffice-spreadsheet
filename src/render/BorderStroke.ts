import { borderLine } from "../model/BorderLines";
import type { BorderSide, BorderStyle } from "../model/CellStyle";
import type { Draw } from "./Draw";

export function paintCellBorders(
  draw: Draw, x: number, y: number, width: number, height: number, border: BorderStyle | undefined,
): void {
  if (!border) return;
  const right = x + width;
  const bottom = y + height;
  if (border.top) stroke(draw, border.top, x, y, right, y);
  if (border.right) stroke(draw, border.right, right, y, right, bottom);
  if (border.bottom) stroke(draw, border.bottom, x, bottom, right, bottom);
  if (border.left) stroke(draw, border.left, x, y, x, bottom);
  if (border.diagonal?.down) stroke(draw, border.diagonal.stroke, x, y, right, bottom);
  if (border.diagonal?.up) stroke(draw, border.diagonal.stroke, x, bottom, right, y);
}

function stroke(draw: Draw, [style, color]: BorderSide, x1: number, y1: number, x2: number, y2: number): void {
  const { width, dash } = borderLine(style);
  if (style === "double") {
    const length = Math.hypot(x2 - x1, y2 - y1) || 1;
    const nx = (y2 - y1) / length;
    const ny = (x1 - x2) / length;
    draw.line(x1 - nx, y1 - ny, x2 - nx, y2 - ny, color, width);
    draw.line(x1 + nx, y1 + ny, x2 + nx, y2 + ny, color, width);
  } else {
    draw.line(x1, y1, x2, y2, color, width, dash);
  }
}
