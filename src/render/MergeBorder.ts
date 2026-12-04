import type { BorderStyle } from "../model/CellStyle";
import type { Sheet } from "../model/Sheet";

/** 合并格只画左上角，边框要从整块各边的格子汇总。 */
export function visibleBorder(sheet: Sheet, ri: number, ci: number): BorderStyle | undefined {
  const merge = sheet.merges.getFirstIncludes(ri, ci);
  if (!merge || !merge.multiple()) {
    return storedBorder(sheet, ri, ci);
  }
  const border: BorderStyle = {};
  const anchor = storedBorder(sheet, merge.sri, merge.sci);
  for (let c = merge.sci; c <= merge.eci; c += 1) {
    const top = storedBorder(sheet, merge.sri, c)?.top;
    const bottom = storedBorder(sheet, merge.eri, c)?.bottom;
    if (top) {
      border.top = top;
    }
    if (bottom) {
      border.bottom = bottom;
    }
  }
  for (let r = merge.sri; r <= merge.eri; r += 1) {
    const left = storedBorder(sheet, r, merge.sci)?.left;
    const right = storedBorder(sheet, r, merge.eci)?.right;
    if (left) {
      border.left = left;
    }
    if (right) {
      border.right = right;
    }
  }
  border.right ??= anchor?.right;
  border.bottom ??= anchor?.bottom;
  border.diagonal = anchor?.diagonal;
  return border.top || border.right || border.bottom || border.left || border.diagonal ? border : undefined;
}

/** 相邻格共用边只画一次：右/下优先，左/上让给邻居的右/下。 */
export function paintableBorder(sheet: Sheet, ri: number, ci: number): BorderStyle | undefined {
  const border = visibleBorder(sheet, ri, ci);
  if (!border) {
    return undefined;
  }
  const merge = sheet.merges.getFirstIncludes(ri, ci);
  const sri = merge?.sri ?? ri;
  const sci = merge?.sci ?? ci;
  const out: BorderStyle = { diagonal: border.diagonal };
  if (border.right) {
    out.right = border.right;
  }
  if (border.bottom) {
    out.bottom = border.bottom;
  }
  if (border.top && !hasSide(sheet, prevVisibleRow(sheet, sri), sci, "bottom")) {
    out.top = border.top;
  }
  if (border.left && !hasSide(sheet, sri, sheet.visibleDimension("column", sci - 1, -1), "right")) {
    out.left = border.left;
  }
  return out.top || out.right || out.bottom || out.left || out.diagonal ? out : undefined;
}

function hasSide(sheet: Sheet, ri: number | undefined, ci: number | undefined, side: keyof BorderStyle): boolean {
  if (ri === undefined || ri < 0 || ci === undefined || ci < 0) {
    return false;
  }
  const origin = sheet.mergeOrigin(ri, ci);
  return !!visibleBorder(sheet, origin.ri, origin.ci)?.[side];
}

function prevVisibleRow(sheet: Sheet, ri: number): number | undefined {
  const order = sheet.autoFilter.viewRows;
  if (sheet.autoFilter.active() && order.length) {
    for (let index = order.indexOf(ri) - 1; index >= 0; index -= 1) {
      if (!sheet.isRowHidden(order[index])) return order[index];
    }
    return undefined;
  }
  return sheet.visibleDimension("row", ri - 1, -1);
}

function storedBorder(sheet: Sheet, ri: number, ci: number): BorderStyle | undefined {
  return sheet.styles[sheet.getCell(ri, ci)?.style ?? -1]?.border;
}
