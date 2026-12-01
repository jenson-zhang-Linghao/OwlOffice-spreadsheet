import { normalizeCommentGuid } from "../../model/CellComment";
import type { Sheet } from "../../model/Sheet";
import { expr2xy } from "../../shared/alphabet";
import { child, parseXml } from "./chartXml";

export type ExcelNote = { ri: number; ci: number; text: string; threadId?: string };

export function excelAnnotationAddress(ref?: string): { ri: number; ci: number } | undefined {
  if (!ref || !/^\$?[A-Z]{1,3}\$?[1-9]\d{0,6}$/i.test(ref)) return undefined;
  const [ci, ri] = expr2xy(ref);
  return ci < 16384 && ri < 1048576 ? { ri, ci } : undefined;
}

export function readExcelNotes(xml: string): ExcelNote[] {
  const root = parseXml(xml);
  const authors = child(root, "authors")?.children ?? [];
  const comments = child(root, "commentList")?.children ?? [];
  return comments.flatMap((comment) => {
    const address = excelAnnotationAddress(comment.attrs.ref);
    if (comment.name !== "comment" || !address) return [];
    const author = authors[Number(comment.attrs.authorId)]?.text;
    const threadId = author?.startsWith("tc=")
      ? normalizeCommentGuid(author.slice(3)) ?? normalizeCommentGuid(comment.attrs.uid)
      : undefined;
    const text = (child(comment, "text")?.children ?? []).map((node) =>
      node.name === "t" ? node.text : node.name === "r" ? child(node, "t")?.text ?? "" : "").join("");
    return text.trim() || threadId ? [{ ...address, text, threadId }] : [];
  });
}

export function applyExcelNotes(sheet: Sheet, notes: readonly ExcelNote[]): void {
  for (const { ri, ci, text, threadId } of notes) {
    if (threadId) continue;
    sheet.rows.getCellOrNew(ri, ci).note = text;
    sheet.rows.len = Math.max(sheet.rows.len, ri + 1);
    sheet.cols.len = Math.max(sheet.cols.len, ci + 1);
  }
}
