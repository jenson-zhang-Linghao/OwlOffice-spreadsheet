import type ExcelJS from "exceljs";
import { translateFormula } from "../edit/fillSeries";
import { Evaluator, supportedExpression } from "../formula/Evaluator";
import { Parser } from "../formula/Parser";
import { Lexer } from "../formula/Lexer";
import { cellDisplay, type Cell } from "./Cell";
import { CellRange } from "./CellRange";
import type { Sheet } from "./Sheet";
import { DEFAULT_STYLE, type CellStyle } from "./CellStyle";

export const CELL_STYLE_PRESETS = [
  { id: "normal", label: "常规", style: { bgcolor: "#ffffff", color: "#0a0a0a", numFmt: "General" } },
  { id: "bad", label: "差", style: { bgcolor: "#fce0e4", color: "#992037" } },
  { id: "good", label: "好", style: { bgcolor: "#dff2e4", color: "#176344" } },
  { id: "neutral", label: "适中", style: { bgcolor: "#fbefca", color: "#764e12" } },
] satisfies Array<{ id: string; label: string; style: CellStyle }>;

export const TABLE_STYLE_PRESETS = [
  { id: "green", label: "绿色条纹表格", theme: "TableStyleMedium4", header: "#216752", stripe: "#e1f0e9" },
  { id: "blue", label: "蓝色条纹表格", theme: "TableStyleMedium2", header: "#245980", stripe: "#e2eff9" },
  { id: "plum", label: "紫色条纹表格", theme: "TableStyleMedium5", header: "#694981", stripe: "#efe6f5" },
];

export type ConditionalRule = {
  ref: string;
  kind: "greaterThan" | "lessThan" | "equal" | "between" | "text" | "duplicate" | "colorScale" | "expression" | "native";
  native?: ExcelJS.ConditionalFormattingRule;
  stopIfTrue?: boolean;
  sourcePriority?: number;
  first?: number | string;
  second?: number;
  scope?: string;
  color?: string;
  fill?: string;
  stops?: ColorScaleStop[];
};

type ColorScaleStop = {
  type: "min" | "max" | "num" | "percent" | "percentile";
  value?: number;
  color: string;
};

export const DEFAULT_COLOR_SCALE: ColorScaleStop[] = [
  { type: "min", color: "#f8696b" },
  { type: "percentile", value: 50, color: "#ffeb84" },
  { type: "max", color: "#63be7b" },
];

export type StyledTable = {
  ref: string;
  theme: string;
  name: string;
  header: boolean;
  striped: boolean;
};


export function displayStyleForSheet(sheet: Sheet): (ri: number, ci: number) => CellStyle {
  if (!sheet.conditionalRules.length && !sheet.styledTables.length) {
    return (ri, ci) => sheet.getCellStyle(ri, ci);
  }
  const tables = sheet.styledTables.map((table) => ({ ...table, range: CellRange.valueOf(table.ref) }));
  let evaluator: Evaluator | undefined;
  const rules = sheet.conditionalRules.map((rule) => ({
    rule,
    range: CellRange.valueOf(rule.ref),
    counts: undefined as Map<string, number> | undefined,
    scale: undefined as Array<{ value: number; color: string }> | undefined,
  }));
  return (ri, ci) => {
    const style = sheet.getCellStyle(ri, ci);
    const table = tables.find((entry) => entry.range.includes(ri, ci));
    if (table) {
      const theme = TABLE_STYLE_PRESETS.find((entry) => entry.theme === table.theme) ?? TABLE_STYLE_PRESETS[0];
      const position = ri - table.range.sri;
      const base = sheet.styles[sheet.getCell(ri, ci)?.style ?? -1];
      if (table.header && position === 0) {
        if (!base?.bgcolor) style.bgcolor = theme.header;
        if (!base?.color || base.color === DEFAULT_STYLE.color) style.color = "#ffffff";
        style.font = { ...style.font, bold: base?.font?.bold ?? true };
      } else if (table.striped && (position - Number(table.header)) % 2 === 0) {
        if (!base?.bgcolor) style.bgcolor = theme.stripe;
      }
    }
    const cell = sheet.getCell(ri, ci);
    // Higher priority wins per property. Only stopIfTrue blocks all later rules.
    let filled = false, colored = false, bold = false, italic = false, strike = false;
    for (const entry of rules) {
      if (!entry.range.includes(ri, ci) || entry.rule.kind === "native") continue;
      if (entry.rule.kind === "expression") {
        const formula = translateFormula("=" + entry.rule.first, ri - entry.range.sri, ci - entry.range.sci, sheet.name);
        try {
          evaluator ??= new Evaluator(sheet, [sheet], new Set(), { dirty: new Set(), computed: new Set() });
          const ast = new Parser(new Lexer(formula.slice(1)).tokenize()).parse();
          if (!supportedExpression(ast)) continue;
          const result = evaluator.evaluate(ast);
          if (result !== true && !(typeof result === "number" && result !== 0)) continue;
        } catch {
          continue;
        }
      } else if (entry.rule.kind === "colorScale") {
        if (filled || typeof cell?.value !== "number" || !entry.rule.stops) continue;
        entry.scale ??= colorScaleThresholds(sheet, entry.range, entry.rule.stops);
        const shade = colorScaleFill(cell.value, entry.scale);
        if (shade) {
          style.bgcolor = shade;
          filled = true;
        }
        continue;
      } else {
        if (!cell) continue;
        if (entry.rule.kind === "duplicate") {
          const scope = entry.rule.scope ? CellRange.valueOf(entry.rule.scope) : entry.range;
          entry.counts ??= duplicateCounts(sheet, scope);
        }
        if (!matches(entry.rule, cell, style, entry.counts)) continue;
      }
      const rule = entry.rule;
      const font = rule.native?.style?.font;
      if (!bold && font?.bold !== undefined) {
        style.font = { ...style.font, bold: font.bold };
        bold = true;
      }
      if (!italic && font?.italic !== undefined) {
        style.font = { ...style.font, italic: font.italic };
        italic = true;
      }
      if (!strike && font?.strike !== undefined) {
        style.strike = font.strike;
        strike = true;
      }
      if (!colored && (rule.color || (rule.kind !== "expression" && !rule.native))) {
        style.color = rule.color ?? "#992037";
        colored = true;
      }
      if (!filled && (rule.fill || (rule.kind !== "expression" && !rule.native))) {
        style.bgcolor = rule.fill ?? "#fce0e4";
        filled = true;
      }
      if (rule.stopIfTrue) break;
    }
    return style;
  };
}

function colorScaleThresholds(sheet: Sheet, range: CellRange, stops: ColorScaleStop[]) {
  let min = Infinity;
  let max = -Infinity;
  const values: number[] = [];
  const percentiles = stops.some(({ type }) => type === "percentile");
  const add = (cell: Cell, ri: number, ci: number) => {
    if (!range.includes(ri, ci) || typeof cell.value !== "number" || !Number.isFinite(cell.value)) return;
    min = Math.min(min, cell.value);
    max = Math.max(max, cell.value);
    if (percentiles) values.push(cell.value);
  };
  sheet.rows.each((ri, row) => {
    if (ri < range.sri || ri > range.eri) return;
    for (const [ci, cell] of Object.entries(row.cells ?? {})) {
      if (!sheet.spills.get(ri, Number(ci))) add(cell, ri, Number(ci));
    }
  });
  for (const { ri, ci, cells } of sheet.spills.entries()) {
    cells.forEach((row, r) => row.forEach((cell, c) => {
      if (r || c) add(cell, ri + r, ci + c);
    }));
  }
  if (!Number.isFinite(min)) return [];
  if (percentiles) values.sort((a, b) => a - b);
  return stops.map(({ type, value = 0, color }) => {
    if (type === "min") return { value: min, color };
    if (type === "max") return { value: max, color };
    if (type === "num") return { value, color };
    const factor = Math.max(0, Math.min(1, value / 100));
    if (type === "percent") return { value: min * (1 - factor) + max * factor, color };
    const position = factor * (values.length - 1);
    const lower = Math.floor(position);
    const mix = position - lower;
    return { value: values[lower] * (1 - mix) + values[Math.ceil(position)] * mix, color };
  }).sort((a, b) => a.value - b.value);
}

function colorScaleFill(value: number, stops: Array<{ value: number; color: string }>): string | undefined {
  if (!stops.length) return undefined;
  const high = stops.findIndex((stop) => value <= stop.value);
  if (high < 0) return stops.at(-1)!.color;
  if (high === 0) return stops[0].color;
  const from = stops[high - 1];
  const to = stops[high];
  const distance = to.value - from.value;
  const fraction = Number.isFinite(distance) ? (value - from.value) / distance
    : (value / 2 - from.value / 2) / (to.value / 2 - from.value / 2);
  const channels = [1, 3, 5].map((index) => {
    const left = parseInt(from.color.slice(index, index + 2), 16);
    const right = parseInt(to.color.slice(index, index + 2), 16);
    return Math.round(left + (right - left) * fraction).toString(16).padStart(2, "0");
  });
  return "#" + channels.join("");
}

function matches(rule: ConditionalRule, cell: Cell, style: CellStyle, counts?: Map<string, number>): boolean {
  if (rule.kind === "text") {
    return cellDisplay(cell, style).toLowerCase().includes(String(rule.first).toLowerCase());
  }
  if (rule.kind === "duplicate") {
    return (counts?.get(duplicateKey(cell)) ?? 0) > 1;
  }
  const value = cell.value;
  const target = rule.first;
  if (typeof value !== "number" || typeof target !== "number") return false;
  if (rule.kind === "greaterThan") return value > target;
  if (rule.kind === "lessThan") return value < target;
  if (rule.kind === "equal") return value === target;
  return value >= target && value <= (rule.second ?? target);
}

function duplicateKey(cell: Cell): string {
  return String(cell.value ?? cell.text ?? "").toLowerCase();
}

function duplicateCounts(sheet: Sheet, range: CellRange): Map<string, number> {
  const counts = new Map<string, number>();
  sheet.rows.each((ri, row) => {
    if (ri < range.sri || ri > range.eri) return;
    for (const [ci, cell] of Object.entries(row.cells ?? {})) {
      if (!range.includes(ri, Number(ci))) continue;
      const key = duplicateKey(cell);
      if (key) counts.set(key, (counts.get(key) ?? 0) + 1);
    }
  });
  return counts;
}

export function parseHomeRange(ref: string): CellRange | undefined {
  if (!/^[A-Z]{1,3}[1-9]\d{0,6}(?::[A-Z]{1,3}[1-9]\d{0,6})?$/i.test(ref)) return undefined;
  const range = CellRange.valueOf(ref.toUpperCase());
  return range.eri < 1048576 && range.eci < 16384 ? range : undefined;
}

export function readConditionalRules(value: unknown): ConditionalRule[] {
  if (!Array.isArray(value)) return [];
  return value.flatMap((item): ConditionalRule[] => {
    if (!item || typeof item.ref !== "string" || !parseHomeRange(item.ref)) return [];
    const { kind, first, second } = item;
    const metadata = {
      ...(item.stopIfTrue === true && { stopIfTrue: true }),
      ...(item.native && typeof item.native === "object" && { native: item.native }),
    };
    if (kind === "native" && metadata.native) return [{ ref: item.ref, kind, ...metadata }];
    if (kind === "colorScale" && Array.isArray(item.stops) && [2, 3].includes(item.stops.length)) {
      const stops: ColorScaleStop[] = [];
      for (const stop of item.stops) {
        if (!stop || !/^#[\da-f]{6}$/i.test(stop.color)) return [];
        const { type, value, color } = stop;
        if (type === "min" || type === "max") stops.push({ type, color });
        else if (["num", "percent", "percentile"].includes(type) && Number.isFinite(value)) stops.push({ type, value, color });
        else return [];
      }
      return [{ ref: item.ref, kind, stops, ...metadata }];
    }
    const valid = kind === "duplicate" || ((kind === "text" || kind === "expression") && typeof first === "string" && !!first)
      || (["equal", "greaterThan", "lessThan", "between"].includes(kind)
        && Number.isFinite(first) && (kind !== "between" || Number.isFinite(second)));
    if (!valid) return [];
    return [{
      ref: item.ref, kind, first, second, ...metadata,
      scope: typeof item.scope === "string" && parseHomeRange(item.scope) ? item.scope : undefined,
      color: /^#[\da-f]{6}$/i.test(item.color) ? item.color : undefined,
      fill: /^#[\da-f]{6}$/i.test(item.fill) ? item.fill : undefined,
    }];
  });
}

export function readStyledTables(value: unknown): StyledTable[] {
  if (!Array.isArray(value)) return [];
  return value.flatMap((item): StyledTable[] => {
    if (!item || typeof item.ref !== "string" || !parseHomeRange(item.ref)
      || typeof item.name !== "string" || !/^[A-Za-z_][\w.]*$/.test(item.name)
      || typeof item.theme !== "string" || !/^TableStyle(?:Light|Medium|Dark)\d+$/.test(item.theme)) return [];
    return [{ ref: item.ref, name: item.name, theme: item.theme, header: !!item.header, striped: !!item.striped }];
  });
}

export function shiftStyledRanges<T extends { ref: string }>(
  items: T[], axis: "row" | "column", index: number, count: number,
): T[] {
  return items.flatMap((item) => {
    const range = CellRange.valueOf(item.ref);
    const start = axis === "row" ? "sri" : "sci";
    const end = axis === "row" ? "eri" : "eci";
    if (count > 0) {
      if (range[start] >= index) range[start] += count;
      if (range[end] >= index) range[end] += count;
    } else if (range[end] >= index) {
      const removedEnd = index - count - 1;
      if (range[start] >= index && range[end] <= removedEnd) return [];
      if (range[start] >= index) range[start] = Math.max(index, range[start] + count);
      range[end] = range[end] <= removedEnd ? index - 1 : range[end] + count;
    }
    return [{ ...item, ref: range.toString() }];
  });
}


export function clearRulesInRanges(rules: ConditionalRule[], ranges: CellRange[]): ConditionalRule[] {
  return rules.flatMap((rule) => {
    const original = CellRange.valueOf(rule.ref);
    const remaining = ranges.reduce((pieces, range) => pieces.flatMap((piece) => subtractRange(piece, range)), [original]);
    if (remaining.length === 1 && remaining[0].equals(original)) return [rule];
    return remaining.map((range) => ({
      ...rule,
      ref: range.toString(),
      ...(rule.kind === "expression" && {
        first: translateFormula("=" + rule.first, range.sri - original.sri, range.sci - original.sci, "").slice(1),
      }),
      scope: rule.kind === "duplicate" ? rule.scope ?? rule.ref : undefined,
    }));
  });
}

export function subtractRange(source: CellRange, cut: CellRange): CellRange[] {
  if (!source.intersects(cut)) return [source];
  const top = Math.max(source.sri, cut.sri);
  const bottom = Math.min(source.eri, cut.eri);
  const left = Math.max(source.sci, cut.sci);
  const right = Math.min(source.eci, cut.eci);
  const rest: CellRange[] = [];
  if (source.sri < top) rest.push(new CellRange(source.sri, source.sci, top - 1, source.eci));
  if (bottom < source.eri) rest.push(new CellRange(bottom + 1, source.sci, source.eri, source.eci));
  if (source.sci < left) rest.push(new CellRange(top, source.sci, bottom, left - 1));
  if (right < source.eci) rest.push(new CellRange(top, right + 1, bottom, source.eci));
  return rest;
}
