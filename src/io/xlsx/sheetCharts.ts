import JSZip from "jszip";
import { SaxesParser } from "saxes";
import { copyCellComment, sheetComments, type AnchoredComment, type CommentAuthor } from "../../model/CellComment";
import type { Sheet } from "../../model/Sheet";
import { parseChartRange, readSheetCharts, type PreservedChart, type SheetChart } from "../../model/SheetChart";
import type { ImageRect } from "../../model/SheetImage";
import type { Workbook } from "../../model/Workbook";
import { readFileSharing, readSheetProtection, readWorkbookProtection } from "../../model/WorkbookProtection";
import { readPageLayout } from "../../model/PageLayout";
import { CHART, CHART_META, DRAWING, DRAWING_SHEET, PACKAGE_REL, REL, chartXml, child, decodeChartXml, parseXml, xmlEscape, type XmlNode } from "./chartXml";
import { applyExcelNotes, readExcelNotes, type ExcelNote } from "./cellNote";
import {
  COMMENT_PERSON_PART, THREADED_COMMENT_PART, commentPeopleXml, linkLegacyPlaceholders,
  readCommentPeople, readThreadedComments, threadedCommentsXml,
} from "./threadedComments";
import { applyManualRowVisibility, manualHiddenOverlap, readManualRowVisibility, writeManualRowVisibility } from "./manualRowVisibility";
import { excelValueFilterColumns, readExcelValueFilters, writeExcelValueFilters } from "./valueFilters";
import { pageBreaksXml, printNamesXml, readPageBreaks, readPrintAreaNames } from "./pageLayout";
import { applyNativeLinks, definedNamesXml, nativeLinkExtras, nativeLinksXml, nativeValidationsXml, readDefinedNames, readNativeLinks, readNativeValidations } from "./nativeMetadata";
import { ARRAY_METADATA_CONTENT_TYPE, ARRAY_METADATA_PATH, arrayMetadataXml, markArrayAnchors } from "./dynamicArrays";

const EMU_PER_PX = 9525;
const CHART_TYPE = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
const CHART_EX = "http://schemas.microsoft.com/office/drawing/2014/chartex";
const CHART_EX_REL = "http://schemas.microsoft.com/office/2014/relationships/chartEx";
const CHART_EX_TYPE = "application/vnd.ms-office.chartex+xml";
const DRAWING_TYPE = "application/vnd.openxmlformats-officedocument.drawing+xml";
const SPREADSHEET = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

export async function writeXlsxSheetParts(bytes: ArrayBuffer, book: Workbook): Promise<ArrayBuffer> {
  const names = book.sheets.map((sheet, index) => printNamesXml(sheet.name, sheet.pageLayout, index)).join("") + definedNamesXml(book);
  const workbookProtection = metadataElement("workbookProtection", readWorkbookProtection(book.protection));
  const fileSharing = metadataElement("fileSharing", readFileSharing(book.fileSharing));
  const sheetProtections = book.sheets.map((sheet) => metadataElement("sheetProtection", readSheetProtection(sheet.protection)));
  const comments = book.sheets.map(sheetComments);
  const manualRows = book.sheets.map(manualHiddenOverlap);
  const filterColumns = book.sheets.map((sheet) => excelValueFilterColumns(sheet.captureFilter()));
  const linkExtras = book.sheets.map(nativeLinkExtras);
  const dynamicArrays = book.sheets.some((sheet) => sheet.spills.active);
  if (!names && !workbookProtection && !fileSharing && !sheetProtections.some(Boolean)
    && !manualRows.some((rows) => rows.length) && !filterColumns.some(Boolean) && !comments.some((entries) => entries.length) && !book.sheets.some((sheet) =>
    sheet.conditionalRules.some((rule) => rule.stopIfTrue) || sheet.charts.length || sheet.preservedCharts.length || sheet.showFormulas || sheet.dataValidations.length || sheet.pageLayout.rowBreaks.length || sheet.pageLayout.columnBreaks.length)
    && !linkExtras.some((links) => links.size) && !dynamicArrays) return bytes;
  const zip = await JSZip.loadAsync(bytes);
  let workbook = await text(zip, "xl/workbook.xml");
  const parts = await workbookParts(zip, workbook);
  if (names) {
    workbook = workbook.includes("</definedNames>")
      ? beforeClose(workbook, "definedNames", names)
      : workbook.includes("<definedNames/>")
        ? workbook.replace("<definedNames/>", `<definedNames>${names}</definedNames>`)
        : workbook.replace("</sheets>", `</sheets><definedNames>${names}</definedNames>`);
  }
  if (fileSharing) {
    workbook = workbook.replace(/<(?:workbookPr|bookViews|sheets)(?=[\s/>])/, (next) => fileSharing + next);
  }
  if (workbookProtection) {
    workbook = workbook.replace(/<(?:bookViews|sheets)(?=[\s/>])/, (next) => workbookProtection + next);
  }
  if (names || workbookProtection || fileSharing) zip.file("xl/workbook.xml", workbook);
  const overrides: string[] = [];
  const people = new Map<string, CommentAuthor>();
  let chartNumber = 0;
  for (const [index, sheet] of book.sheets.entries()) {
    const worksheet = parts.get(sheet.name);
    if (!worksheet) continue;
    if (comments[index].length) {
      const filename = `threadedComment${index + 1}.xml`;
      const path = `xl/threadedComments/${filename}`;
      zip.file(path, threadedCommentsXml(comments[index], people));
      overrides.push(contentType(path, THREADED_COMMENT_PART.contentType));
      await appendRelationship(zip, worksheet, THREADED_COMMENT_PART.relationship, `../threadedComments/${filename}`);
      const legacy = (await relationshipsFor(zip, worksheet)).find(({ type }) => type === `${REL}/comments`);
      if (legacy) zip.file(legacy.part, linkLegacyPlaceholders(await text(zip, legacy.part), comments[index]));
    }
    const layout = sheet.pageLayout;
    const breaks = pageBreaksXml(layout.rowBreaks, "row") + pageBreaksXml(layout.columnBreaks, "col");
    const validations = nativeValidationsXml(sheet.dataValidations);
    const protection = sheetProtections[index];
    const stopRules = new Set(sheet.conditionalRules.flatMap((rule, i) => rule.stopIfTrue ? [i + 1] : []));
    if (stopRules.size || protection || breaks || sheet.showFormulas || filterColumns[index] || manualRows[index].length || validations || linkExtras[index].size || sheet.spills.active) {
      let xml = await text(zip, worksheet);
      if (stopRules.size) {
        xml = xml.replace(/<cfRule\b[^>]*>/g, (tag) => stopRules.has(Number(tag.match(/\bpriority="(\d+)"/)?.[1]))
          ? tag.replace("<cfRule", '<cfRule stopIfTrue="1"') : tag);
      }
      if (protection) xml = xml.replace(/<sheetData\s*\/>|<\/sheetData>/, (tag) => tag + protection);
      if (sheet.spills.active) xml = markArrayAnchors(xml, sheet);
      if (sheet.showFormulas) xml = xml.replace(/<sheetView(?=[\s/>])/, '<sheetView showFormulas="1"');
      if (validations || linkExtras[index].size) {
        const links = nativeLinksXml(xml, linkExtras[index]);
        // Validation and hyperlinks precede printing and drawing elements in worksheet XML.
        xml = links.xml.replace(/<(?:printOptions|pageMargins|pageSetup|headerFooter|rowBreaks|colBreaks|drawing|legacyDrawing|tableParts|extLst|\/worksheet)(?=[\s/>])/,
          (next) => validations + links.block + next);
      }
      if (breaks) {
        const offset = worksheetDrawingOffset(xml, true);
        xml = xml.slice(0, offset) + breaks + xml.slice(offset);
      }
      const ref = sheet.autoFilter.ref;
      const columns = filterColumns[index];
      if (ref && columns) {
        const filtered = writeExcelValueFilters(xml, ref, columns);
        if (filtered === xml) {
          for (const table of await tableParts(zip, worksheet)) {
            const original = await text(zip, table);
            const updated = writeExcelValueFilters(original, ref, columns);
            if (updated === original) continue;
            zip.file(table, updated);
            break;
          }
        }
        xml = filtered;
      }
      zip.file(worksheet, writeManualRowVisibility(xml, manualRows[index]));
    }
    if (!sheet.charts.length && !sheet.preservedCharts.length) continue;
    const drawing = await getOrCreateDrawing(zip, worksheet, index, overrides);
    const relationships = await text(zip, relsPath(drawing)) || emptyRelationships();
    const used = new Set(parseXml(relationships)?.children.map(({ attrs }) => attrs.Id));
    let drawingXml = await text(zip, drawing);
    const firstId = drawingId(drawingXml);
    const anchors = [];
    const links = [];
    for (const chart of sheet.charts) {
      chartNumber += 1;
      const part = `xl/charts/humpChart${chartNumber}.xml`;
      const id = nextRelationshipId(used);
      used.add(id);
      links.push(relationship(id, "chart", `../charts/humpChart${chartNumber}.xml`));
      anchors.push(chartAnchor(sheet, chart, id, firstId + anchors.length));
      zip.file(part, chartXml(sheet, chart, (name) => book.sheetNamed(name)));
      overrides.push(contentType(part, CHART_TYPE));
    }
    for (const original of sheet.preservedCharts) {
      const filename = `preservedChart${++chartNumber}.xml`;
      const part = `xl/charts/${filename}`;
      const id = nextRelationshipId(used);
      used.add(id);
      const type = original.extended ? CHART_EX_REL : `${REL}/chart`;
      links.push(`<Relationship Id="${id}" Type="${type}" Target="../charts/${filename}"/>`);
      anchors.push(chartAnchor(sheet, original, id, firstId + anchors.length));
      zip.file(part, original.xml);
      overrides.push(contentType(part, original.extended ? CHART_EX_TYPE : CHART_TYPE));
      const resources = original.resources.map((resource, i) => {
        const extension = resource.contentType.split("/")[0] === "image" ? resource.contentType.slice(6) : "xml";
        const target = `chartAsset${chartNumber}_${i}.${extension}`;
        zip.file(`xl/charts/${target}`, resource.data);
        overrides.push(contentType(`xl/charts/${target}`, resource.contentType));
        return `<Relationship Id="${xmlEscape(resource.id)}" Type="${xmlEscape(resource.type)}" Target="${target}"/>`;
      });
      if (resources.length) zip.file(relsPath(part), beforeClose(emptyRelationships(), "Relationships", resources.join("")));
    }
    drawingXml = beforeClose(drawingXml, "xdr:wsDr", anchors.join(""));
    zip.file(drawing, drawingXml);
    zip.file(relsPath(drawing), beforeClose(relationships, "Relationships", links.join("")));
  }
  if (people.size) {
    zip.file(COMMENT_PERSON_PART.path, commentPeopleXml(people));
    overrides.push(contentType(COMMENT_PERSON_PART.path, COMMENT_PERSON_PART.contentType));
    await appendRelationship(zip, "xl/workbook.xml", COMMENT_PERSON_PART.relationship, "persons/person.xml");
  }
  if (dynamicArrays) {
    zip.file(ARRAY_METADATA_PATH, arrayMetadataXml);
    overrides.push(contentType(ARRAY_METADATA_PATH, ARRAY_METADATA_CONTENT_TYPE));
    await appendRelationship(zip, "xl/workbook.xml", `${REL}/sheetMetadata`, "metadata.xml");
  }
  if (overrides.length) {
    const types = await text(zip, "[Content_Types].xml");
    zip.file("[Content_Types].xml", beforeClose(types, "Types", overrides.join("")));
  }
  return zip.generateAsync({ type: "arraybuffer", compression: "DEFLATE" });
}

export async function openXlsxArchive(bytes: ArrayBuffer): Promise<{
  input: ArrayBuffer;
  readSheetParts: (book: Workbook) => Promise<void>;
}> {
  const zip = await JSZip.loadAsync(bytes);
  const notes = await detachCommentRelationships(zip);
  let changed = notes.size > 0;
  const workbook = await text(zip, "xl/workbook.xml");
  const worksheets = await workbookParts(zip, workbook);
  const worksheetPaths = new Set(worksheets.values());
  const sheetOptions = new Map<string, ReturnType<typeof readWorksheetOptions>>();
  const drawings = new Set<string>();
  for (const path of worksheets.values()) {
    for (const { part, type } of await relationshipsFor(zip, path)) {
      if (type === `${REL}/drawing`) drawings.add(part);
    }
  }
  const spreadsheetParts = new Set(zip.file(/^xl\/(?:workbook\.xml|styles\.xml|sharedStrings\.xml|worksheets\/[^/]+\.xml|tables\/[^/]+\.xml)$/)
    .map(({ name }) => name));
  for (const part of worksheetPaths) spreadsheetParts.add(part);
  for (const part of spreadsheetParts) {
    let xml = part === "xl/workbook.xml" ? workbook : await text(zip, part);
    const normalized = needsSpreadsheetPrefixes(xml) && normalizePrefixes(xml, { [SPREADSHEET]: "", [REL]: "r" });
    if (normalized) {
      zip.file(part, normalized);
      xml = normalized;
      changed = true;
    }
    if (worksheetPaths.has(part)) sheetOptions.set(part, readWorksheetOptions(xml));
  }
  for (const part of drawings) {
    const xml = await text(zip, part);
    if (/<xdr:wsDr\b/.test(xml)) continue;
    const normalized = normalizePrefixes(xml, { [DRAWING_SHEET]: "xdr", [DRAWING]: "a", [REL]: "r" });
    if (!normalized) continue;
    zip.file(part, normalized);
    changed = true;
  }
  return {
    input: changed ? await zip.generateAsync({ type: "arraybuffer", compression: "DEFLATE" }) : bytes,
    readSheetParts: async (book) => {
      const workbookModel = parseXml(workbook);
      book.protection = readWorkbookProtection(child(workbookModel, "workbookProtection")?.attrs);
      book.fileSharing = readFileSharing(child(workbookModel, "fileSharing")?.attrs);
      const view = child(child(workbookModel, "bookViews"), "workbookView");
      const tab = Number(view?.attrs.activeTab ?? 0);
      const name = child(workbookModel, "sheets")?.children[tab]?.attrs.name;
      const active = book.sheets.findIndex((sheet) => sheet.name === name);
      if (active >= 0) book.activeIndex = active;
      book.definedNames = readDefinedNames(workbookModel);
      const areas = readPrintAreaNames(workbook);
      const annotations = await readAnnotationThreads(zip, worksheets, notes);
      for (const sheet of book.sheets) {
        const part = worksheets.get(sheet.name);
        if (!part) continue;
        const options = sheetOptions.get(part);
        if (!options) continue;
        sheet.protection = options.protection;
        if (options.conditions.length) {
          const priorities = new Set(sheet.conditionalRules.map((rule) => rule.sourcePriority));
          const stops = new Set(options.conditions.filter((entry) => entry.stop).map((entry) => entry.priority));
          if (options.conditions.some((entry) => !priorities.has(entry.priority))) {
            importWarning(book, "部分条件格式无法完整保留，建议另存副本。");
          }
          for (const rule of sheet.conditionalRules) {
            if (rule.sourcePriority !== undefined && stops.has(rule.sourcePriority)) rule.stopIfTrue = true;
            delete rule.sourcePriority;
          }
        }
        sheet.dataValidations = options.validations;
        applyNativeLinks(sheet, options.links);
        applyExcelNotes(sheet, notes.get(part) ?? []);
        let filters = options.filters;
        if (!filters && sheet.autoFilter.active() && sheet.styledTables.length) {
          for (const table of await tableParts(zip, part)) {
            const options = readExcelValueFilters(await text(zip, table));
            if (options?.ref === sheet.autoFilter.ref) {
              filters = options;
              break;
            }
          }
        }
        if (filters) sheet.restoreFilter(filters);
        applyManualRowVisibility(sheet, options.manualHiddenRows);
        for (const { ri, ci, thread } of annotations.get(part) ?? []) {
          const cell = sheet.rows.getCellOrNew(ri, ci);
          if (cell.note || cell.comment) continue;
          cell.comment = thread;
          sheet.rows.len = Math.max(sheet.rows.len, ri + 1);
          sheet.cols.len = Math.max(sheet.cols.len, ci + 1);
        }
        sheet.showFormulas = options.showFormulas;
        sheet.pageLayout = readPageLayout({
          ...sheet.pageLayout,
          printAreas: areas.get(sheet.name) ?? sheet.pageLayout.printAreas,
          rowBreaks: options.rowBreaks,
          columnBreaks: options.columnBreaks,
        });
      }
      if (drawings.size) await readChartParts(zip, book, worksheets);
    },
  };
}

function readWorksheetOptions(xml: string) {
  const protection = /<(?:[\w.-]+:)?sheetProtection\b[^>]*>/.exec(xml)?.[0];
  return {
    conditions: Array.from(xml.matchAll(/<cfRule\b[^>]*>/g), ([tag]) => ({
      priority: Number(tag.match(/\bpriority=["'](\d+)/)?.[1]),
      stop: /\bstopIfTrue=["'](?:1|true)["']/.test(tag),
    })),
    protection: readSheetProtection(protection ? parseXml(protection.replace(/\/?\s*>$/, "/>"))?.attrs : undefined),
    validations: readNativeValidations(xml),
    links: readNativeLinks(xml),
    filters: readExcelValueFilters(xml),
    manualHiddenRows: readManualRowVisibility(xml),
    showFormulas: /<(?:[\w.-]+:)?sheetView\b[^>]*\bshowFormulas\s*=\s*(["'])(?:1|true)\1/.test(xml),
    rowBreaks: readPageBreaks(xml, "row"),
    columnBreaks: readPageBreaks(xml, "col"),
  };
}

function metadataElement(name: string, attrs: Record<string, string>): string {
  const values = Object.entries(attrs).map(([key, value]) => ` ${key}="${xmlEscape(value)}"`).join("");
  return values ? `<${name}${values}/>` : "";
}

async function readAnnotationThreads(zip: JSZip, parts: ReadonlyMap<string, string>, notes: ReadonlyMap<string, ExcelNote[]>):
  Promise<Map<string, AnchoredComment[]>> {
  const people = new Map<string, CommentAuthor>();
  for (const entry of await relationshipsFor(zip, "xl/workbook.xml")) {
    if (entry.type !== COMMENT_PERSON_PART.relationship) continue;
    for (const [id, author] of readCommentPeople(await text(zip, entry.part))) people.set(id, author);
  }
  const roots = new Map<string, { part: string; comment: AnchoredComment }>();
  for (const part of parts.values()) {
    for (const link of await relationshipsFor(zip, part)) {
      if (link.type !== THREADED_COMMENT_PART.relationship) continue;
      for (const comment of readThreadedComments(await text(zip, link.part), people)) {
        roots.set(comment.thread.root.id, { part, comment });
      }
    }
  }
  const placed = new Map<string, AnchoredComment[]>();
  const add = (part: string, comment: AnchoredComment) => {
    const entries = placed.get(part) ?? [];
    entries.push(comment);
    placed.set(part, entries);
  };
  const claimed = new Set<string>();
  for (const [part, entries] of notes) {
    for (const { threadId, ri, ci } of entries) {
      const root = threadId ? roots.get(threadId) : undefined;
      if (!threadId || !root) continue;
      const thread = claimed.has(threadId) ? copyCellComment(root.comment.thread) : root.comment.thread;
      add(part, { ...root.comment, ri, ci, thread });
      claimed.add(threadId);
    }
  }
  for (const [id, { part, comment }] of roots) {
    if (!claimed.has(id) && comment.ri >= 0 && comment.ci >= 0) add(part, comment);
  }
  return placed;
}

async function appendRelationship(zip: JSZip, part: string, type: string, target: string): Promise<void> {
  const rels = relsPath(part);
  const xml = await text(zip, rels) || emptyRelationships();
  const ids = new Set(parseXml(xml)?.children.map(({ attrs }) => attrs.Id));
  const relation = `<Relationship Id="${nextRelationshipId(ids)}" Type="${type}" Target="${target}"/>`;
  zip.file(rels, beforeClose(xml, "Relationships", relation));
}

async function detachCommentRelationships(zip: JSZip): Promise<Map<string, ExcelNote[]>> {
  // ExcelJS assumes fixed filenames for comments and VML. Read notes through their
  // actual relationships, including notes whose cells are absent from sheetData.
  const notes = new Map<string, ExcelNote[]>();
  for (const worksheet of zip.file(/^xl\/worksheets\/[^/]+\.xml$/)) {
    const rels = relsPath(worksheet.name);
    const links = parseXml(await text(zip, rels))?.children ?? [];
    const commentLinks = links.filter((link) => link.attrs.Type?.endsWith("/comments"));
    if (!commentLinks.length) continue;

    const entries = [];
    for (const { attrs } of commentLinks) {
      const part = attrs.TargetMode !== "External" && attrs.Target ? resolvePart(worksheet.name, attrs.Target) : undefined;
      if (part) entries.push(...readExcelNotes(await text(zip, part)));
    }
    notes.set(worksheet.name, entries);
    const otherLinks = links.filter((link) => !commentLinks.includes(link)).map(({ attrs }) => {
      const fields = Object.entries(attrs).map(([name, value]) => ` ${name}="${xmlEscape(value)}"`).join("");
      return `<Relationship${fields}/>`;
    }).join("");
    zip.file(rels, beforeClose(emptyRelationships(), "Relationships", otherLinks));
  }
  return notes;
}

function needsSpreadsheetPrefixes(xml: string): boolean {
  for (const [, prefix, , uri] of xml.matchAll(/\bxmlns(?::([\w.-]+))?\s*=\s*(["'])(.*?)\2/g)) {
    if ((uri === SPREADSHEET && prefix) || (uri === REL && prefix !== "r")) return true;
  }
  return false;
}

function normalizePrefixes(xml: string, prefixes: Record<string, string>): string | undefined {
  // ExcelJS compares the lexical tag names and does not resolve equivalent namespace prefixes.
  const parser = new SaxesParser({ xmlns: true });
  const result = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'];
  const stack: string[] = [];
  parser.on("opentag", (tag) => {
    const prefix = prefixes[tag.uri];
    const name = prefix === "" ? tag.local : prefix ? `${prefix}:${tag.local}` : tag.name;
    const attrs = new Map(Object.values(tag.attributes).map((attr) => [
      prefixes[attr.uri] ? `${prefixes[attr.uri]}:${attr.local}` : attr.name, attr.value,
    ]));
    if (!stack.length) for (const [uri, mapped] of Object.entries(prefixes)) {
      attrs.set(mapped ? `xmlns:${mapped}` : "xmlns", uri);
    }
    const attributes = [...attrs].map(([key, value]) => ` ${key}="${xmlEscape(value)}"`).join("");
    result.push(`<${name}${attributes}>`);
    stack.push(name);
  });
  parser.on("text", (value) => { result.push(xmlEscape(value)); });
  parser.on("cdata", (value) => { result.push(xmlEscape(value)); });
  parser.on("closetag", () => { result.push(`</${stack.pop()}>`); });
  try {
    parser.write(xml).close();
    return result.join("");
  } catch {
    return undefined;
  }
}

function importWarning(book: Workbook, message: string): void {
  if (!book.importWarnings.includes(message)) book.importWarnings.push(message);
}

async function preserveChart(zip: JSZip, book: Workbook, part: string, xml: string, bounds: ImageRect, extended: boolean): Promise<PreservedChart> {
  const resources: PreservedChart["resources"] = [];
  const relationships = await relationshipsFor(zip, part);
  for (const { id, type, part: target } of relationships) {
    const extension = target.split(".").pop()?.toLowerCase();
    let contentType: string | undefined;
    if (type.endsWith("/chartStyle")) contentType = "application/vnd.ms-office.chartstyle+xml";
    else if (type.endsWith("/chartColorStyle")) contentType = "application/vnd.ms-office.chartcolorstyle+xml";
    else if (type === `${REL}/image` && extension && /^(png|jpe?g|gif|bmp)$/.test(extension)) {
      contentType = `image/${extension === "jpg" ? "jpeg" : extension}`;
    }
    const file = zip.file(target);
    if (!contentType || !file) {
      importWarning(book, "部分图表附属资源无法完整保留。");
      continue;
    }
    resources.push({ id, type, contentType, data: await file.async("uint8array") });
  }
  return { xml, bounds, extended, resources };
}

async function readChartParts(zip: JSZip, book: Workbook, parts: Map<string, string>): Promise<void> {
  for (const sheet of book.sheets) {
    const worksheet = parts.get(sheet.name);
    if (!worksheet) continue;
    const linkedDrawing = (await relationshipsFor(zip, worksheet)).find((entry) => entry.type.endsWith("/drawing"));
    if (!linkedDrawing) continue;
    const drawing = parseXml(await text(zip, linkedDrawing.part));
    const charts = new Map((await relationshipsFor(zip, linkedDrawing.part)).map((entry) => [entry.id, entry]));
    const configs: SheetChart[] = [];
    for (const item of drawing?.children ?? []) {
      const anchor = item.name === "AlternateContent" ? child(item, "Choice")?.children.find((node) => node.name.endsWith("Anchor")) : item;
      if (!anchor) continue;
      const choice = child(child(anchor, "AlternateContent"), "Choice");
      const frame = child(anchor, "graphicFrame") ?? child(choice, "graphicFrame");
      if (!frame) continue;
      const reference = child(child(child(frame, "graphic"), "graphicData"), "chart");
      const linkedChart = charts.get(idAttr(reference) ?? "");
      if (!linkedChart || !(linkedChart.type.endsWith("/chart") || linkedChart.type === CHART_EX_REL)) continue;
      const bounds = readBounds(sheet, anchor);
      const chartText = await text(zip, linkedChart.part);
      if (!bounds || !chartText) {
        importWarning(book, "部分图表附属资源无法完整保留。");
        continue;
      }
      let preserveAnalysis = false;
      const external = decodeChartXml(chartText, sheet.name, () => { preserveAnalysis = true; });
      const description = child(child(frame, "nvGraphicFramePr"), "cNvPr")?.attrs.descr;
      const local = decodeMetadata(description);
      if (!external && (!local || preserveAnalysis)) {
        sheet.preservedCharts.push(await preserveChart(zip, book, linkedChart.part, chartText, bounds, linkedChart.type === CHART_EX_REL));
        importWarning(book, "部分图表暂不支持预览，保存时将保留原图表。");
        continue;
      }
      const id = local && !configs.some((item) => item.id === local.id)
        ? local.id : configs.reduce((max, item) => Math.max(max, item.id), -1) + 1;
      // Keep original blank and nonnumeric columns when the native chart omits them.
      const originalRange = local && parseChartRange(local.ref);
      const nativeRange = external && parseChartRange(external.ref);
      const preserveSource = local && (!external || (!external.bindings && originalRange && nativeRange && originalRange.contains(nativeRange)));
      const config = preserveSource
        ? { ...local, ...external, ref: local.ref, direction: local.direction, categories: local.categories, headers: local.headers }
        : external!;
      configs.push({ ...config, id, bounds });
    }
    sheet.charts = readSheetCharts(configs);
  }
}

async function getOrCreateDrawing(zip: JSZip, worksheet: string, index: number, overrides: string[]): Promise<string> {
  const existing = (await relationshipsFor(zip, worksheet)).find((entry) => entry.type.endsWith("/drawing"));
  if (existing && zip.file(existing.part)) return existing.part;
  const part = `xl/drawings/humpCharts${index + 1}.xml`;
  const worksheetRels = await text(zip, relsPath(worksheet)) || emptyRelationships();
  const used = new Set(parseXml(worksheetRels)?.children.map(({ attrs }) => attrs.Id));
  const id = nextRelationshipId(used);
  const drawingTag = `<drawing xmlns:r="${REL}" r:id="${id}"/>`;
  const worksheetXml = await text(zip, worksheet);
  const offset = worksheetDrawingOffset(worksheetXml);
  zip.file(worksheet, worksheetXml.slice(0, offset) + drawingTag + worksheetXml.slice(offset));
  zip.file(relsPath(worksheet), beforeClose(worksheetRels, "Relationships", relationship(id, "drawing", `../drawings/humpCharts${index + 1}.xml`)));
  zip.file(part, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="${DRAWING_SHEET}" xmlns:a="${DRAWING}"></xdr:wsDr>`);
  overrides.push(contentType(part, DRAWING_TYPE));
  return part;
}

function worksheetDrawingOffset(xml: string, beforeDrawing = false): number {
  const followsDrawing = new Set(["legacyDrawing", "legacyDrawingHF", "picture", "oleObjects", "controls", "webPublishItems", "tableParts", "extLst"]);
  if (beforeDrawing) followsDrawing.add("drawing");
  const parser = new SaxesParser();
  let depth = 0;
  let offset = -1;
  parser.on("opentag", ({ name }) => {
    if (depth === 1 && offset < 0 && followsDrawing.has(name)) offset = xml.lastIndexOf("<", parser.position - 1);
    depth += 1;
  });
  parser.on("closetag", () => { depth -= 1; });
  parser.write(xml).close();
  return offset >= 0 ? offset : xml.lastIndexOf("</worksheet>");
}

function drawingId(xml: string): number {
  let max = 0;
  for (const match of xml.matchAll(/<xdr:cNvPr\b[^>]*\bid="(\d+)"/g)) max = Math.max(max, Number(match[1]));
  return max + 1;
}

function chartAnchor(sheet: Sheet, chart: SheetChart | PreservedChart, id: string, objectId: number): string {
  const { x, y, width, height } = chart.bounds;
  const col = anchorOffset(x, sheet.cols.len, (ci) => sheet.cols.visibleWidth(ci), 16384);
  const row = anchorOffset(y, sheet.rows.len, (ri) => sheet.visibleRowHeight(ri), 1048576);
  const meta = "kind" in chart ? ` descr="${xmlEscape(CHART_META + JSON.stringify(chart))}"` : "";
  const namespace = "extended" in chart && chart.extended ? CHART_EX : CHART;
  return `<xdr:oneCellAnchor><xdr:from><xdr:col>${col.index}</xdr:col><xdr:colOff>${col.offset}</xdr:colOff>
<xdr:row>${row.index}</xdr:row><xdr:rowOff>${row.offset}</xdr:rowOff></xdr:from>
<xdr:ext cx="${Math.round(width * EMU_PER_PX)}" cy="${Math.round(height * EMU_PER_PX)}"/>
<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${objectId}" name="Chart ${objectId}"${meta}/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>
<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>
<a:graphic><a:graphicData uri="${namespace}"><c:chart xmlns:c="${namespace}" xmlns:r="${REL}" r:id="${id}"/></a:graphicData></a:graphic>
</xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor>`;
}

function anchorOffset(value: number, length: number, sizeAt: (index: number) => number, limit: number): { index: number; offset: number } {
  let offset = Math.max(0, value);
  for (let index = 0; index < Math.min(length, limit); index += 1) {
    const size = sizeAt(index);
    if (offset < size) return { index, offset: Math.round(offset * EMU_PER_PX) };
    offset -= size;
  }
  const size = Math.max(1, sizeAt(length));
  return { index: Math.min(limit - 1, length + Math.floor(offset / size)), offset: Math.round(offset % size * EMU_PER_PX) };
}

function readBounds(sheet: Sheet, anchor: XmlNode): ImageRect | undefined {
  const position = child(anchor, "pos");
  const from = child(anchor, "from");
  const to = child(anchor, "to");
  const ext = child(anchor, "ext");
  const offset = (node: XmlNode, axis: "row" | "col"): number => {
    const index = Math.max(0, Math.min(axis === "row" ? 1048575 : 16383, Number(xmlNodeValue(node, axis)) || 0));
    const withinCell = (Number(xmlNodeValue(node, `${axis}Off`)) || 0) / EMU_PER_PX;
    return (axis === "row" ? sheet.rowTop(index) : sheet.colLeft(index)) + withinCell;
  };
  const x = from ? offset(from, "col") : Number(position?.attrs.x) / EMU_PER_PX;
  const y = from ? offset(from, "row") : Number(position?.attrs.y) / EMU_PER_PX;
  const width = to ? offset(to, "col") - x : Number(ext?.attrs.cx) / EMU_PER_PX;
  const height = to ? offset(to, "row") - y : Number(ext?.attrs.cy) / EMU_PER_PX;
  return [x, y, width, height].every(Number.isFinite) && width > 0 && height > 0 ? { x, y, width, height } : undefined;
}

function xmlNodeValue(node: XmlNode, name: string): string {
  return child(node, name)?.text.trim() ?? "";
}

function decodeMetadata(value: string | undefined): SheetChart | undefined {
  if (!value?.startsWith(CHART_META)) return undefined;
  try {
    return readSheetCharts([JSON.parse(value.slice(CHART_META.length))])[0];
  } catch {
    return undefined;
  }
}

async function workbookParts(zip: JSZip, workbookXml: string): Promise<Map<string, string>> {
  const workbook = "xl/workbook.xml";
  const nodes = child(parseXml(workbookXml), "sheets")?.children ?? [];
  const links = new Map((await relationshipsFor(zip, workbook)).map((entry) => [entry.id, entry.part]));
  const result = new Map<string, string>();
  for (const node of nodes) {
    const path = links.get(idAttr(node) ?? "");
    if (path && node.attrs.name) result.set(node.attrs.name, path);
  }
  return result;
}

function idAttr(node: XmlNode | undefined): string | undefined {
  return node && Object.entries(node.attrs).find(([key]) => key.endsWith(":id"))?.[1];
}

async function relationshipsFor(zip: JSZip, source: string): Promise<Array<{ id: string; part: string; type: string }>> {
  const links = parseXml(await text(zip, relsPath(source)))?.children ?? [];
  return links.flatMap(({ attrs }) => {
    if (!attrs.Id || !attrs.Target || !attrs.Type || attrs.TargetMode === "External") return [];
    const part = resolvePart(source, attrs.Target);
    return part ? [{ id: attrs.Id, type: attrs.Type, part }] : [];
  });
}

async function tableParts(zip: JSZip, worksheet: string): Promise<string[]> {
  const links = await relationshipsFor(zip, worksheet);
  return links.filter(({ type }) => type === `${REL}/table`).map(({ part }) => part);
}

function resolvePart(source: string, target: string): string | undefined {
  const path = target.startsWith("/") ? [] : source.split("/").slice(0, -1);
  for (const piece of target.split("/")) {
    if (piece === "..") {
      if (path.pop() === undefined) return undefined;
    } else if (piece && piece !== ".") {
      path.push(piece);
    }
  }
  return path.join("/");
}

function relsPath(part: string): string {
  const slash = part.lastIndexOf("/") + 1;
  return `${part.slice(0, slash)}_rels/${part.slice(slash)}.rels`;
}

function relationship(id: string, type: "chart" | "drawing", target: string): string {
  return `<Relationship Id="${id}" Type="${REL}/${type}" Target="${target}"/>`;
}

function emptyRelationships(): string {
  return `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="${PACKAGE_REL}"></Relationships>`;
}

function nextRelationshipId(used: Set<string>): string {
  let index = 1;
  while (used.has(`rId${index}`)) index += 1;
  return `rId${index}`;
}

function contentType(part: string, type: string): string {
  return `<Override PartName="/${part}" ContentType="${type}"/>`;
}

function beforeClose(xml: string, tag: string, fragment: string): string {
  return xml.replace(`</${tag}>`, () => `${fragment}</${tag}>`);
}

async function text(zip: JSZip, path: string): Promise<string> {
  return await zip.file(path)?.async("string") ?? "";
}
