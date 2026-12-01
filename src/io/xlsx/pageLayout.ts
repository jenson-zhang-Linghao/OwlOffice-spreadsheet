import type ExcelJS from "exceljs";
import { formatRepeatBand, PAPERS, parseRepeatBand, readPageLayout, type PageLayout } from "../../model/PageLayout";
import { child, parseXml, xmlEscape } from "./chartXml";
import { extensionFromUrl, imageToDataUrl } from "./imageAnchor";

const PX_PER_INCH = 96;

export function writePageLayout(excel: ExcelJS.Workbook, worksheet: ExcelJS.Worksheet, layout: PageLayout): void {
  const { top, right, bottom, left } = layout.margins;
  Object.assign(worksheet.pageSetup, {
    paperSize: PAPERS.find(({ id }) => id === layout.paper)!.excel,
    orientation: layout.orientation,
    margins: { top: top / PX_PER_INCH, right: right / PX_PER_INCH, bottom: bottom / PX_PER_INCH,
      left: left / PX_PER_INCH, header: 0, footer: 0 },
    scale: Math.round(layout.scale * 100),
    fitToPage: layout.fitWidth > 0 || layout.fitHeight > 0,
    fitToWidth: layout.fitWidth,
    fitToHeight: layout.fitHeight,
    showGridLines: layout.printGridLines,
    showRowColHeaders: layout.printHeadings,
  });
  if (layout.background) {
    worksheet.addBackgroundImage(excel.addImage({
      base64: layout.background,
      extension: extensionFromUrl(layout.background),
    }));
  }
}

export function readExcelPageLayout(excel: ExcelJS.Workbook, worksheet: ExcelJS.Worksheet): PageLayout {
  const setup = worksheet.pageSetup;
  const view = worksheet.views?.[0];
  const imageId = worksheet.getBackgroundImageId();
  const margins = setup.margins;
  return readPageLayout({
    paper: PAPERS.find(({ excel }) => excel === Number(setup.paperSize))?.id,
    orientation: setup.orientation,
    scale: (setup.scale ?? 100) / 100,
    fitWidth: setup.fitToPage ? setup.fitToWidth : 0,
    fitHeight: setup.fitToPage ? setup.fitToHeight : 0,
    margins: margins && {
      top: margins.top * PX_PER_INCH, right: margins.right * PX_PER_INCH,
      bottom: margins.bottom * PX_PER_INCH, left: margins.left * PX_PER_INCH,
    },
    printAreas: setup.printArea?.split("&&"),
    repeatRows: parseRepeatBand(setup.printTitlesRow ?? "", "row"),
    repeatColumns: parseRepeatBand(setup.printTitlesColumn ?? "", "column"),
    printGridLines: setup.showGridLines,
    printHeadings: setup.showRowColHeaders,
    showGridLines: view?.showGridLines,
    showHeadings: view?.showRowColHeaders,
    background: imageId == null ? undefined : imageToDataUrl(excel.getImage(Number(imageId))),
  });
}

export function printNamesXml(sheetName: string, layout: PageLayout, sheetIndex: number): string {
  const quotedName = `'${sheetName.replaceAll("'", "''")}'`;
  const ref = (address: string) => `${quotedName}!${address.replace(/([A-Z]+)([1-9]\d*)?/g, (_, col, row) => `$${col}${row ? `$${row}` : ""}`)}`;
  const definedName = (name: string, refs: string[]) => refs.length
    ? `<definedName name="_xlnm.${name}" localSheetId="${sheetIndex}">${xmlEscape(refs.map(ref).join(","))}</definedName>`
    : "";
  const areas = layout.printAreas.map((area) => area.includes(":") ? area : `${area}:${area}`);
  const rows = formatRepeatBand(layout.repeatRows, "row").replace(/\d+/g, "$$$&");
  const columns = formatRepeatBand(layout.repeatColumns, "column");
  return definedName("Print_Area", areas) + definedName("Print_Titles", [rows, columns].filter(Boolean));
}

export function readPrintAreaNames(workbook: string): Map<string, string[]> {
  const model = parseXml(workbook);
  const sheets = child(model, "sheets")?.children ?? [];
  const result = new Map<string, string[]>();
  for (const node of child(model, "definedNames")?.children ?? []) {
    if (node.attrs.name !== "_xlnm.Print_Area") continue;
    const sheet = sheets[Number(node.attrs.localSheetId)]?.attrs.name;
    if (!sheet) continue;
    const addresses = [...node.text.matchAll(/!\s*(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)(?=\s*(?:,|$))/gi)]
      .map((match) => match[1]);
    if (addresses.length) result.set(sheet, [...(result.get(sheet) ?? []), ...addresses]);
  }
  return result;
}

export function pageBreaksXml(indices: number[], axis: "row" | "col"): string {
  if (!indices.length) return "";
  const max = axis === "row" ? 16383 : 1048575;
  const breaks = indices.map((index) => `<brk id="${index}" min="0" max="${max}" man="1"/>`).join("");
  return `<${axis}Breaks count="${indices.length}" manualBreakCount="${indices.length}">${breaks}</${axis}Breaks>`;
}

export function readPageBreaks(worksheet: string, axis: "row" | "col"): number[] {
  const tags = new RegExp(`<(?:[\\w.-]+:)?${axis}Breaks\\b[^>]*>([\\s\\S]*?)<\\/(?:[\\w.-]+:)?${axis}Breaks>`);
  const block = tags.exec(worksheet)?.[1];
  if (!block) return [];
  return [...block.matchAll(/<(?:[\w.-]+:)?brk\b([^>]*)>/g)].flatMap(([, attrs]) => {
    const id = /(?:^|\s)id=(["'])(\d+)\1/.exec(attrs)?.[2];
    return id && /(?:^|\s)man=(["'])(1|true)\1/.test(attrs) ? [Number(id)] : [];
  });
}
