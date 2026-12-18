import type { Sheet } from "../../model/Sheet";
import type { Workbook } from "../../model/Workbook";
import type { DataValidation, DefinedName } from "../../model/WorkbookMetadata";
import { expr2xy, xy2expr } from "../../shared/alphabet";
import { child, parseXml, xmlEscape, type XmlNode } from "./chartXml";

export function readDefinedNames(workbook: XmlNode | undefined): DefinedName[] {
  const sheets = child(workbook, "sheets")?.children ?? [];
  return (child(workbook, "definedNames")?.children ?? []).flatMap(({ attrs, text }) => {
    if (!attrs.name || !text || /^_xlnm\.Print_(?:Area|Titles)$/i.test(attrs.name)) return [];
    const scope = attrs.localSheetId === undefined ? undefined : sheets[Number(attrs.localSheetId)]?.attrs.name;
    if (attrs.localSheetId !== undefined && !scope) return [];
    return [{ name: attrs.name, formula: text, scope, hidden: attrs.hidden, comment: attrs.comment }];
  });
}

export function definedNamesXml(book: Workbook): string {
  return book.definedNames.map(({ name, formula, scope, hidden, comment }) => {
    const index = scope ? book.sheets.findIndex((sheet) => sheet.name === scope) : -1;
    if (scope && index < 0) return "";
    const attrs = attributesXml({ name, localSheetId: index >= 0 ? String(index) : undefined, hidden, comment });
    return `<definedName${attrs}>${xmlEscape(formula.replace(/^=/, ""))}</definedName>`;
  }).join("");
}

export function readNativeValidations(xml: string): DataValidation[] {
  const block = xml.match(/<dataValidations(?=[\s>])[^>]*>[\s\S]*?<\/dataValidations>/)?.[0];
  if (!block) return [];
  return (parseXml(block)?.children ?? []).flatMap((node) => node.name === "dataValidation" && node.attrs.sqref
    ? [{ attributes: node.attrs, formula1: child(node, "formula1")?.text, formula2: child(node, "formula2")?.text }]
    : []);
}

export function nativeValidationsXml(rules: readonly DataValidation[]): string {
  if (!rules.length) return "";
  const entries = rules.map(({ attributes, formula1, formula2 }) =>
    `<dataValidation${attributesXml(attributes)}>${formulaXml("formula1", formula1)}${formulaXml("formula2", formula2)}</dataValidation>`);
  return `<dataValidations count="${entries.length}">${entries.join("")}</dataValidations>`;
}

export function readNativeLinks(xml: string): Record<string, string>[] {
  const block = xml.match(/<hyperlinks(?=[\s>])[^>]*>[\s\S]*?<\/hyperlinks>/)?.[0];
  return block ? (parseXml(block)?.children ?? []).map(({ attrs }) => attrs) : [];
}

export function applyNativeLinks(sheet: Sheet, links: Record<string, string>[]): void {
  for (const { ref, location, tooltip, display } of links) {
    if (!/^[A-Z]{1,3}[1-9]\d{0,6}$/.test(ref ?? "")) continue;
    const [ci, ri] = expr2xy(ref);
    if (!location && !sheet.getCell(ri, ci)?.hyperlink) continue;
    const cell = sheet.rows.getCellOrNew(ri, ci);
    if (location && !cell.hyperlink) {
      cell.hyperlink = `#${location}`;
      cell.text ??= display ?? location;
    }
    cell.hyperlinkTooltip = tooltip;
    sheet.rows.len = Math.max(sheet.rows.len, ri + 1);
    sheet.cols.len = Math.max(sheet.cols.len, ci + 1);
  }
}

export function nativeLinkExtras(sheet: Sheet): Map<string, { location?: string; tooltip?: string }> {
  const extras = new Map<string, { location?: string; tooltip?: string }>();
  sheet.rows.each((ri, row) => {
    for (const [ci, cell] of Object.entries(row.cells ?? {})) {
      if (!cell.hyperlink) continue;
      const location = cell.hyperlink.startsWith("#") ? cell.hyperlink.slice(1) : undefined;
      if (location || cell.hyperlinkTooltip) extras.set(xy2expr(Number(ci), ri), { location, tooltip: cell.hyperlinkTooltip });
    }
  });
  return extras;
}

export function nativeLinksXml(xml: string, extras: ReturnType<typeof nativeLinkExtras>): { xml: string; block: string } {
  const block = xml.match(/<hyperlinks>.*?<\/hyperlinks>/s)?.[0] ?? "";
  const links: Array<Record<string, string | undefined>> = (parseXml(block)?.children ?? []).map(({ attrs }) => ({
    ...attrs, ...(extras.get(attrs.ref)?.tooltip ? { tooltip: extras.get(attrs.ref)!.tooltip } : {}),
  }));
  for (const [ref, { location, tooltip }] of extras) {
    if (location) links.push({ ref, location, tooltip });
  }
  return {
    xml: block ? xml.replace(block, "") : xml,
    block: links.length ? `<hyperlinks>${links.map((attrs) => `<hyperlink${attributesXml(attrs)}/>`).join("")}</hyperlinks>` : "",
  };
}

function attributesXml(attributes: Record<string, string | undefined>): string {
  return Object.entries(attributes).filter(([key, value]) => /^[\w.:-]+$/.test(key) && value !== undefined)
    .map(([key, value]) => ` ${key}="${xmlEscape(value!).replaceAll("\n", "&#10;").replaceAll("\r", "&#13;").replaceAll("\t", "&#9;")}"`).join("");
}

function formulaXml(tag: string, value: string | undefined): string {
  return value === undefined ? "" : `<${tag}>${xmlEscape(value)}</${tag}>`;
}
