import { isBadgeFilterValue, type AutoFilterJson } from "../../model/AutoFilter";
import { CellRange } from "../../model/CellRange";
import { child, parseXml, xmlEscape } from "./chartXml";

const filterElement = /<((?:[\w.-]+:)?autoFilter)(?=[\s/>])[^>]*(?:\/>|>[\s\S]*?<\/\1\s*>)/;
const cellRange = /^\$?[A-Z]{1,3}\$?[1-9]\d{0,6}(?::\$?[A-Z]{1,3}\$?[1-9]\d{0,6})?$/i;

export function excelValueFilterColumns(state: AutoFilterJson): string {
  if (!state.ref) return "";
  const range = CellRange.valueOf(state.ref);
  return (state.filters ?? []).map(({ ci, operator, value }) => {
    if (ci < range.sci || ci > range.eci || (operator !== "in" && operator !== "value-in")) return "";
    const values = operator === "value-in" ? value : value.filter((entry) => !isBadgeFilterValue(entry));
    if (!values.length) return "";
    const entries = values.filter(Boolean).map((entry) =>
      `<filter val="${xmlEscape(entry).replaceAll("\n", "&#10;").replaceAll("\r", "&#13;").replaceAll("\t", "&#9;")}"/>`).join("");
    return `<filterColumn colId="${ci - range.sci}"><filters${values.includes("") ? ' blank="1"' : ""}>${entries}</filters></filterColumn>`;
  }).join("");
}

export function writeExcelValueFilters(xml: string, ref: string, columns: string): string {
  return xml.replace(filterElement, (matched) => {
    const element = parseXml(matched);
    if (element?.attrs.ref !== ref) return matched;
    return `<autoFilter ref="${xmlEscape(ref)}">${columns}</autoFilter>`;
  });
}

export function readExcelValueFilters(xml: string): AutoFilterJson | undefined {
  const filter = parseXml(filterElement.exec(xml)?.[0] ?? "");
  const ref = filter?.attrs.ref;
  if (!ref || !cellRange.test(ref)) return undefined;
  const range = CellRange.valueOf(ref);
  const filters = filter!.children.flatMap((item) => {
    const index = Number(item.attrs.colId);
    if (item.name !== "filterColumn" || !Number.isInteger(index) || index < 0 || index >= range.colCount()) return [];
    const list = child(item, "filters");
    if (!list || list.children.some((value) => value.name !== "filter")) return [];
    const values = new Set(list.children.flatMap(({ attrs }) => attrs.val === undefined ? [] : [attrs.val]));
    if (list.attrs.blank === "1" || list.attrs.blank === "true") values.add("");
    return values.size ? [{ ci: range.sci + index, operator: "value-in", value: [...values] }] : [];
  });
  return filters.length ? { ref, filters } : undefined;
}
