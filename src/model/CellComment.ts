import type { Sheet } from "./Sheet";
import { xy2expr } from "../shared/alphabet";

export type CommentAuthor = Readonly<{
  id: string;
  name: string;
  userId?: string;
  providerId?: string;
}>;

export type CommentMention = Readonly<{
  id: string;
  person: CommentAuthor;
  start: number;
  length: number;
}>;

export type CommentMessage = Readonly<{
  id: string;
  author: CommentAuthor;
  text: string;
  date?: string;
  parentId?: string;
  mentions?: readonly CommentMention[];
}>;

export type CellComment = Readonly<{
  root: CommentMessage;
  replies: readonly CommentMessage[];
  resolved: boolean;
}>;

export type AnchoredComment = { ri: number; ci: number; ref: string; thread: CellComment };

export function commentGuid(): string {
  if (typeof crypto.randomUUID === "function") return `{${crypto.randomUUID().toUpperCase()}}`;
  const bytes = crypto.getRandomValues(new Uint8Array(16));
  bytes[6] = (bytes[6] & 15) | 64;
  bytes[8] = (bytes[8] & 63) | 128;
  const hex = Array.from(bytes, (byte) => byte.toString(16).padStart(2, "0")).join("").toUpperCase();
  return `{${hex.slice(0, 8)}-${hex.slice(8, 12)}-${hex.slice(12, 16)}-${hex.slice(16, 20)}-${hex.slice(20)}}`;
}

export function normalizeCommentGuid(value: unknown): string | undefined {
  if (typeof value !== "string") return undefined;
  const id = value.startsWith("{") && value.endsWith("}") ? value.slice(1, -1) : value;
  return /^[\da-f]{8}(?:-[\da-f]{4}){3}-[\da-f]{12}$/i.test(id) ? `{${id.toUpperCase()}}` : undefined;
}

export function copyCellComment(thread: CellComment): CellComment {
  const ids = new Map([thread.root, ...thread.replies].map(({ id }) => [id, commentGuid()]));
  return {
    root: { ...thread.root, id: ids.get(thread.root.id)!,
      mentions: thread.root.mentions?.map((mention) => ({ ...mention, id: commentGuid() })) },
    replies: thread.replies.map((reply) => ({
      ...reply, id: ids.get(reply.id)!, parentId: ids.get(reply.parentId ?? "") ?? ids.get(thread.root.id),
      mentions: reply.mentions?.map((mention) => ({ ...mention, id: commentGuid() })),
    })),
    resolved: thread.resolved,
  };
}

export function sheetComments(sheet: Sheet): AnchoredComment[] {
  const output: AnchoredComment[] = [];
  sheet.rows.each((ri, row) => {
    for (const [key, cell] of Object.entries(row.cells ?? {})) {
      if (!cell.comment) continue;
      const ci = Number(key);
      output.push({ ri, ci, ref: xy2expr(ci, ri), thread: cell.comment });
    }
  });
  return output.sort((a, b) => a.ri - b.ri || a.ci - b.ci);
}

export function readCellComment(value: unknown): CellComment | undefined {
  if (!value || typeof value !== "object") return undefined;
  const thread = value as Partial<CellComment>;
  const root = readMessage(thread.root);
  if (!root) return undefined;
  const replies = Array.isArray(thread.replies)
    ? thread.replies.flatMap((entry) => readMessage(entry) ?? [])
    : [];
  return { root, replies, resolved: thread.resolved === true };
}

function readAuthor(value: unknown): CommentAuthor | undefined {
  if (!value || typeof value !== "object") return undefined;
  const entry = value as Partial<CommentAuthor>;
  const id = normalizeCommentGuid(entry.id);
  if (!id || typeof entry.name !== "string") return undefined;
  return {
    id, name: entry.name,
    userId: typeof entry.userId === "string" ? entry.userId : undefined,
    providerId: typeof entry.providerId === "string" ? entry.providerId : undefined,
  };
}

function readMessage(value: unknown): CommentMessage | undefined {
  if (!value || typeof value !== "object") return undefined;
  const entry = value as Partial<CommentMessage>;
  const id = normalizeCommentGuid(entry.id);
  const author = readAuthor(entry.author);
  if (!id || !author || typeof entry.text !== "string") return undefined;
  const mentions = Array.isArray(entry.mentions) ? entry.mentions.flatMap((mention) => {
    const id = normalizeCommentGuid(mention?.id);
    const person = readAuthor(mention?.person);
    return id && person && Number.isInteger(mention.start) && mention.start >= 0 &&
      Number.isInteger(mention.length) && mention.length >= 0 ? [{ id, person, start: mention.start, length: mention.length }] : [];
  }) : undefined;
  return {
    id, author, text: entry.text,
    date: typeof entry.date === "string" && Number.isFinite(Date.parse(entry.date)) ? entry.date : undefined,
    parentId: normalizeCommentGuid(entry.parentId),
    mentions: mentions?.length ? mentions : undefined,
  };
}
