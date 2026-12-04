import { CellRange } from "../model/CellRange";
import { cloneCell, type Cell } from "../model/Cell";
import { BORDER_EDGES, type BorderEdge, type BorderSide, type BorderStyle } from "../model/CellStyle";
import type { BorderLine } from "../model/BorderLines";
import type { Sheet } from "../model/Sheet";
import type { BorderMode } from "./FormatAction";
import type { EditCommand } from "./EditCommand";
import type { EditHost } from "./EditHost";

export type BorderPosition = BorderEdge | "horizontal" | "vertical" | "diagonalDown" | "diagonalUp";
export type BorderPattern = Partial<Record<BorderPosition, BorderSide | null>>;

const ADJACENT: Record<BorderEdge, [number, number, BorderEdge]> = {
  top: [-1, 0, "bottom"], right: [0, 1, "left"], bottom: [1, 0, "top"], left: [0, -1, "right"],
};

export class ApplyBorderCommand implements EditCommand {
  private readonly sheet: Sheet;
  private readonly ranges: CellRange[];
  private readonly pattern: BorderPattern;
  private readonly clearAll: boolean;
  private before = new Map<string, Cell | undefined>();

  constructor(
    private readonly host: EditHost,
    ranges: CellRange | CellRange[],
    mode: BorderMode | BorderPattern,
    color: string,
    line: BorderLine = "thin",
    private readonly mayEdit: (ri: number, ci: number) => boolean = () => true,
  ) {
    this.sheet = host.sheet();
    this.ranges = (Array.isArray(ranges) ? ranges : [ranges]).map((range) => expandBorderRange(this.sheet, range));
    this.pattern = typeof mode === "string" ? borderPattern(mode, [line, color]) : mode;
    this.clearAll = mode === "none" || Object.values(this.pattern).filter((value) => value === null).length === 8;
  }

  do(): void {
    const sheet = this.sheet;
    this.before = new Map();
    const changes = new Map<string, { ri: number; ci: number; border: BorderStyle }>();
    const change = (ri: number, ci: number): BorderStyle => {
      const key = `${ri},${ci}`;
      const existing = changes.get(key);
      if (existing) return existing.border;
      const border = sheet.rawStyle(ri, ci).border ?? {};
      changes.set(key, { ri, ci, border });
      this.before.set(key, cloneCell(sheet.rows.getCell(ri, ci)));
      return border;
    };
    const setSide = (ri: number, ci: number, edge: BorderEdge, stroke: BorderSide | null) => {
      setBorderSide(change, sheet, ri, ci, edge, stroke);
      const [dr, dc, opposite] = ADJACENT[edge];
      const row = ri + dr;
      const col = ci + dc;
      if (row < 0 || col < 0 || row >= sheet.rows.len || col >= sheet.cols.len || !this.mayEdit(row, col)) return;
      if (sheet.styles[sheet.rows.getCell(row, col)?.style ?? -1]?.border?.[opposite]) {
        setBorderSide(change, sheet, row, col, opposite, stroke);
      }
    };

    for (const range of this.ranges) {
      if (this.clearAll) {
        sheet.rows.each((ri, row) => {
          if (ri < range.sri - 1 || ri > range.eri + 1) return;
          for (const [column, cell] of Object.entries(row.cells ?? {})) {
            const ci = Number(column);
            const border = sheet.styles[cell.style ?? -1]?.border;
            if (!border) continue;
            if (range.includes(ri, ci)) {
              const next = change(ri, ci);
              for (const edge of BORDER_EDGES) delete next[edge];
              delete next.diagonal;
            } else if (this.mayEdit(ri, ci)) {
              for (const edge of BORDER_EDGES) {
                const [dr, dc] = ADJACENT[edge];
                if (border[edge] && range.includes(ri + dr, ci + dc)) delete change(ri, ci)[edge];
              }
            }
          }
        });
        continue;
      }
      visitEdges(sheet, range, this.pattern, setSide);
      sheet.merges.forEach((merge) => {
        if (!range.contains(merge)) return;
        const bottom = merge.eri === range.eri ? this.pattern.bottom : this.pattern.horizontal;
        const right = merge.eci === range.eci ? this.pattern.right : this.pattern.vertical;
        const anchor = sheet.styles[sheet.rows.getCell(merge.sri, merge.sci)?.style ?? -1]?.border;
        if (bottom !== undefined && merge.eri !== merge.sri && anchor?.bottom) {
          setBorderSide(change, sheet, merge.sri, merge.sci, "bottom", bottom);
        }
        if (right !== undefined && merge.eci !== merge.sci && anchor?.right) {
          setBorderSide(change, sheet, merge.sri, merge.sci, "right", right);
        }
      });
      const { diagonalDown, diagonalUp } = this.pattern;
      if (diagonalDown === undefined && diagonalUp === undefined) continue;
      range.each((ri, ci) => {
        const origin = sheet.mergeOrigin(ri, ci);
        if (origin.ri !== ri || origin.ci !== ci) return;
        const previous = sheet.styles[sheet.rows.getCell(ri, ci)?.style ?? -1]?.border?.diagonal;
        const down = diagonalDown === undefined ? previous?.down : !!diagonalDown;
        const up = diagonalUp === undefined ? previous?.up : !!diagonalUp;
        const stroke = diagonalDown || diagonalUp || previous?.stroke;
        if (stroke && (up || down)) change(ri, ci).diagonal = { stroke, up, down };
        else if (previous) delete change(ri, ci).diagonal;
      });
    }
    for (const { ri, ci, border } of changes.values()) {
      sheet.setCellBorder(ri, ci, BORDER_EDGES.some((side) => border[side]) || border.diagonal ? border : undefined);
    }
    this.host.afterChange();
  }

  undo(): void {
    this.sheet.restoreCells(this.before);
    this.host.afterChange();
  }
}

export function borderPattern(mode: BorderMode, stroke: BorderSide): BorderPattern {
  const [style, color] = stroke;
  const box: BorderPattern = { top: stroke, bottom: stroke, left: stroke, right: stroke };
  const bottom = (line: string): BorderSide => [line, color];
  switch (mode) {
    case "all": return { ...box, horizontal: stroke, vertical: stroke };
    case "outside": return box;
    case "inside": return { horizontal: stroke, vertical: stroke };
    case "none": return {
      top: null, right: null, bottom: null, left: null, horizontal: null, vertical: null, diagonalUp: null, diagonalDown: null,
    };
    case "thickOutside": return borderPattern("outside", ["thick", color]);
    case "doubleBottom": return { bottom: bottom("double") };
    case "thickBottom": return { bottom: bottom("thick") };
    case "topBottom": return { top: [style, color], bottom: stroke };
    case "topThickBottom": return { top: ["thin", color], bottom: bottom("thick") };
    case "topDoubleBottom": return { top: ["thin", color], bottom: bottom("double") };
    default: return { [mode]: stroke };
  }
}

export function expandBorderRange(sheet: Sheet, range: CellRange): CellRange {
  let expanded = range;
  let previous: CellRange;
  do {
    previous = expanded;
    sheet.merges.forEach((merge) => {
      if (merge.intersects(expanded) && !expanded.contains(merge)) expanded = expanded.union(merge);
    });
  } while (expanded !== previous);
  return expanded;
}

function setBorderSide(
  change: (ri: number, ci: number) => BorderStyle,
  sheet: Sheet, ri: number, ci: number, edge: BorderEdge, stroke: BorderSide | null,
): void {
  if (stroke) change(ri, ci)[edge] = stroke;
  else if (sheet.styles[sheet.rows.getCell(ri, ci)?.style ?? -1]?.border?.[edge]) delete change(ri, ci)[edge];
}

function visitEdges(
  sheet: Sheet, range: CellRange, pattern: BorderPattern,
  write: (ri: number, ci: number, edge: BorderEdge, line: BorderSide | null) => void,
): void {
  const { sri, sci, eri, eci } = range;
  const { top, right, bottom, left, horizontal, vertical } = pattern;
  if (top !== undefined || bottom !== undefined) {
    for (let ci = sci; ci <= eci; ci += 1) {
      if (top !== undefined) write(sri, ci, "top", top);
      if (bottom !== undefined) write(eri, ci, "bottom", bottom);
    }
  }
  if (left !== undefined || right !== undefined) {
    for (let ri = sri; ri <= eri; ri += 1) {
      if (left !== undefined) write(ri, sci, "left", left);
      if (right !== undefined) write(ri, eci, "right", right);
    }
  }
  if (horizontal === undefined && vertical === undefined) return;
  range.each((ri, ci) => {
    const merge = sheet.merges.getFirstIncludes(ri, ci);
    if (horizontal !== undefined && ri < eri && (!merge || ri === merge.eri)) {
      write(ri, ci, "bottom", horizontal);
      write(ri + 1, ci, "top", horizontal);
    }
    if (vertical !== undefined && ci < eci && (!merge || ci === merge.eci)) {
      write(ri, ci, "right", vertical);
      write(ri, ci + 1, "left", vertical);
    }
  });
}
