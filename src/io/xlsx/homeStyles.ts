import type ExcelJS from "exceljs";
import { translateFormula } from "../../edit/fillSeries";
import { CellRange } from "../../model/CellRange";
import { parseHomeRange, readConditionalRules, readStyledTables, type ConditionalRule } from "../../model/HomeStyles";
import type { Sheet } from "../../model/Sheet";
import { stringAt, xy2expr } from "../../shared/alphabet";
import { cssToArgb, excelColorToCss } from "./excelColor";

type ExcelTableModel = { name: string; tableRef: string; headerRow: boolean; totalsRow: boolean; style?: ExcelJS.TableStyleProperties };

function ruleColors(rule: ExcelJS.ConditionalFormattingRule) {
  const style = rule.style;
  const color = style?.font?.color ? excelColorToCss(style.font.color, "#992037") : undefined;
  const pattern = style?.fill?.type === "pattern" ? style.fill : undefined;
  const background = pattern?.fgColor ?? pattern?.bgColor;
  const fill = background ? excelColorToCss(background, "#fce0e4") : undefined;
  return { color, fill };
}

export function readHomeStyles(worksheet: ExcelJS.Worksheet, sheet: Sheet): void {
  // The worksheet model also rebuilds the complete cell data. Read just the style metadata.
  const { conditionalFormattings = [] } = worksheet as ExcelJS.Worksheet & {
    conditionalFormattings?: ExcelJS.ConditionalFormattingOptions[];
  };
  const tables = worksheet.getTables() as unknown as { model: ExcelTableModel }[];
  const rules = conditionalFormattings.flatMap(({ ref, rules }) => rules.flatMap<ConditionalRule & { priority: number }>((rule) => {
    const areas = ref.trim().split(/\s+/).map((address) => address.replaceAll("$", ""));
    if (areas.length > 1 && rule.type === "expression" && rule.formulae?.[0]) {
      // Excel evaluates relative references from the first area's top-left cell.
      const origin = parseHomeRange(areas[0]);
      if (!origin || !areas.every(parseHomeRange)) return [];
      const formula = "=" + String(rule.formulae[0]).replace(/^=/, "");
      return areas.map((area) => {
        const start = CellRange.valueOf(area);
        const first = translateFormula(formula, start.sri - origin.sri, start.sci - origin.sci, sheet.name).slice(1);
        return { ref: area, kind: "expression" as const, first, native: rule, priority: rule.priority, ...ruleColors(rule) };
      });
    }
    if (areas.length === 1) ref = areas[0];
    if (!parseHomeRange(ref)) return [];
    if (rule.type === "colorScale") {
      const stops = rule.cfvo?.map(({ type, value }, i) => ({
        type, value, color: excelColorToCss(rule.color?.[i], "#ffffff"),
      }));
      return readConditionalRules([{ ref, kind: "colorScale", stops }]).map((entry) => ({ ...entry, priority: rule.priority }));
    }
    const { color, fill } = ruleColors(rule);
    if (rule.type === "cellIs" && (rule.operator === "greaterThan" || rule.operator === "lessThan"
        || rule.operator === "equal" || rule.operator === "between")) {
      const first = Number(rule.formulae?.[0]);
      const second = rule.operator === "between" ? Number(rule.formulae?.[1]) : undefined;
      if (Number.isFinite(first) && (rule.operator !== "between" || Number.isFinite(second))) {
        return [{ ref, kind: rule.operator, first, second, color, fill, native: rule, priority: rule.priority }];
      }
    }
    if (rule.type === "containsText" && rule.operator === "containsText") {
      return [{ ref, kind: "text", first: rule.text, color, fill, native: rule, priority: rule.priority }];
    }
    if (rule.type === "expression") {
      const formula = String(rule.formulae?.[0] ?? "");
      const duplicateScope = /COUNTIF\((\$[A-Z]+\$\d+:\$[A-Z]+\$\d+),/.exec(formula)?.[1]?.replaceAll("$", "");
      if (duplicateScope && parseHomeRange(duplicateScope)
        && formula === duplicateFormula(CellRange.valueOf(ref), CellRange.valueOf(duplicateScope))) {
        const scope = CellRange.valueOf(duplicateScope).equals(CellRange.valueOf(ref)) ? undefined : duplicateScope;
        return [{ ref, kind: "duplicate", scope, color, fill, priority: rule.priority }];
      }
      const match = /^ISNUMBER\(SEARCH\("((?:[^"]|"")*)",[A-Z]+\d+\)\)$/.exec(formula);
      if (match) {
        const first = match[1].replace(/""/g, '"').replace(/~([~*?])/g, "$1");
        return [{ ref, kind: "text", first, color, fill, priority: rule.priority }];
      }
      if (formula) return [{ ref, kind: "expression", first: formula.replace(/^=/, ""), color, fill, native: rule, priority: rule.priority }];
    }
    return [{ ref, kind: "native", native: rule, priority: rule.priority }];
  }));
  sheet.conditionalRules = rules.sort((a, b) => a.priority - b.priority).flatMap((rule) =>
    readConditionalRules([rule]).map((entry) => ({ ...entry, sourcePriority: rule.priority })));
  sheet.styledTables = readStyledTables(tables.flatMap(({ model: table }) => {
    const range = parseHomeRange(table.tableRef);
    if (!range || (table.totalsRow && range.rowCount() < 2)) return [];
    if (table.totalsRow) range.eri -= 1;
    return [{
      ref: range.toString(),
      theme: table.style?.theme ?? "TableStyleMedium2",
      name: table.name,
      header: table.headerRow,
      striped: table.style?.showRowStripes,
    }];
  }));
}

export function writeHomeStyles(worksheet: ExcelJS.Worksheet, sheet: Sheet, tableNames: Set<string>): Set<string> {
  for (const [index, rule] of sheet.conditionalRules.entries()) {
    const range = CellRange.valueOf(rule.ref);
    const native = writeRule(rule, range, index + 1);
    if (!native) continue;
    worksheet.addConditionalFormatting({
      ref: rule.ref,
      rules: [native],
    });
  }
  const tableFilters = new Set<string>();
  for (const table of sheet.styledTables) {
    const range = CellRange.valueOf(table.ref);
    if (sheet.merges.intersects(range)) continue;
    const headerCells = worksheet.getRow(range.sri + 1);
    const names = Array.from({ length: range.colCount() }, (_, index) => headerCells.getCell(range.sci + index + 1).value);
    const hasHeaders = table.header && names.every((name) => typeof name === "string" && name.trim() && name.length <= 255)
      && new Set(names.map((name) => String(name).trim().toLowerCase())).size === names.length;
    const columns = names.map((name, index) => ({
      name: hasHeaders ? String(name) : `Column${index + 1}`,
      filterButton: hasHeaders,
    }));
    const rows = Array.from({ length: range.rowCount() - Number(hasHeaders) }, (_, offset) => {
      const row = worksheet.getRow(range.sri + 1 + Number(hasHeaders) + offset);
      return columns.map((_, index) => row.getCell(range.sci + index + 1).value);
    });
    let name = table.name;
    let suffix = 2;
    while (tableNames.has(name.toLowerCase())) name = `${table.name}_${suffix++}`;
    tableNames.add(name.toLowerCase());
    worksheet.addTable({
      name,
      ref: xy2expr(range.sci, range.sri),
      headerRow: hasHeaders,
      columns,
      rows,
      style: { theme: table.theme as ExcelJS.TableStyleProperties["theme"], showRowStripes: table.striped },
    });
    if (hasHeaders) tableFilters.add(table.ref);
  }
  return tableFilters;
}

function writeRule(rule: ConditionalRule, range: CellRange, priority: number): ExcelJS.ConditionalFormattingRule | undefined {
  if (rule.kind === "native") return rule.native && { ...rule.native, priority };
  if (rule.kind === "colorScale") {
    if (!rule.stops) return undefined;
    return {
      type: "colorScale", priority,
      cfvo: rule.stops.map(({ type, value }) => ({ type, value })),
      color: rule.stops.map(({ color }) => ({ argb: cssToArgb(color) })),
    };
  }
  const style: Partial<ExcelJS.Style> = { ...rule.native?.style };
  const defaults = !rule.native && rule.kind !== "expression";
  const color = rule.color ?? (defaults ? "#992037" : undefined);
  const fill = rule.fill ?? (defaults ? "#fce0e4" : undefined);
  const original = rule.native && ruleColors(rule.native);
  if (color && color !== original?.color) style.font = { ...style.font, color: { argb: cssToArgb(color) } };
  if (fill && fill !== original?.fill) style.fill = { type: "pattern", pattern: "solid", fgColor: { argb: cssToArgb(fill) } };
  if (rule.kind === "expression") {
    return { type: "expression", formulae: [String(rule.first)], style, priority };
  }
  if (rule.kind === "duplicate") {
    return { type: "expression", formulae: [duplicateFormula(range, rule.scope ? CellRange.valueOf(rule.scope) : range)], priority, style };
  }
  if (rule.kind === "text") {
    const cell = xy2expr(range.sci, range.sri);
    const text = String(rule.first).replace(/([~*?])/g, "~$1").replace(/"/g, '""');
    return { type: "expression", formulae: [`ISNUMBER(SEARCH("${text}",${cell}))`], priority, style };
  }
  const formulae = rule.kind === "between" ? [rule.first, rule.second] : [rule.first];
  return { type: "cellIs", operator: rule.kind, formulae, priority, style };
}

function duplicateFormula(range: CellRange, scope: CellRange): string {
  const cell = xy2expr(range.sci, range.sri);
  const start = `$${stringAt(scope.sci)}$${scope.sri + 1}`;
  const end = `$${stringAt(scope.eci)}$${scope.eri + 1}`;
  const criteria = `IF(ISTEXT(${cell}),SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(${cell},"~","~~"),"*","~*"),"?","~?"),${cell})`;
  return `AND(${cell}<>"",COUNTIF(${start}:${end},${criteria})>1)`;
}
