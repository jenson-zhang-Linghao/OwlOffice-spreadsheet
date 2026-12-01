import {
  normalizeCommentGuid, type AnchoredComment, type CellComment, type CommentAuthor,
  type CommentMention, type CommentMessage,
} from "../../model/CellComment";
import { child, parseXml, xmlEscape } from "./chartXml";
import { excelAnnotationAddress } from "./cellNote";

const THREAD_NAMESPACE = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments";
const THREAD_REL_NAMESPACE = "http://schemas.microsoft.com/office/2017/10/relationships";
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

export const THREADED_COMMENT_PART = {
  contentType: "application/vnd.ms-excel.threadedcomments+xml",
  relationship: `${THREAD_REL_NAMESPACE}/threadedComment`,
};

export const COMMENT_PERSON_PART = {
  contentType: "application/vnd.ms-excel.person+xml",
  relationship: `${THREAD_REL_NAMESPACE}/person`,
  path: "xl/persons/person.xml",
};

export function readCommentPeople(xml: string): Map<string, CommentAuthor> {
  const people = new Map<string, CommentAuthor>();
  for (const person of parseXml(xml)?.children ?? []) {
    if (person.name !== "person") continue;
    const id = normalizeCommentGuid(person.attrs.id);
    if (!id) continue;
    const { displayName, userId, providerId } = person.attrs;
    people.set(id, { id, name: decodeXstring(displayName ?? "未知作者"),
      userId: userId === undefined ? undefined : decodeXstring(userId),
      providerId: providerId === undefined ? undefined : decodeXstring(providerId) });
  }
  return people;
}

export function readThreadedComments(xml: string, people: ReadonlyMap<string, CommentAuthor>): AnchoredComment[] {
  const threads = new Map<string, AnchoredComment & { replies: CommentMessage[] }>();
  const messages = new Map<string, CommentMessage>();
  const personFor = (raw: string | undefined): CommentAuthor | undefined => {
    const id = normalizeCommentGuid(raw);
    return id ? people.get(id) ?? { id, name: "未知作者" } : undefined;
  };
  for (const item of parseXml(xml)?.children ?? []) {
    if (item.name !== "threadedComment") continue;
    const { ref, dT: date, personId, id: rawId, parentId: rawParent, done } = item.attrs;
    const id = normalizeCommentGuid(rawId);
    const author = personFor(personId);
    const parentId = normalizeCommentGuid(rawParent);
    if (!id || !author || messages.has(id)) continue;

    const mentions = child(item, "mentions")?.children.flatMap((node): CommentMention[] => {
      const id = normalizeCommentGuid(node.attrs.mentionId);
      const person = personFor(node.attrs.mentionpersonId);
      const start = Number(node.attrs.startIndex);
      const length = Number(node.attrs.length);
      return node.name === "mention" && id && person && Number.isInteger(start) && start >= 0 &&
        Number.isInteger(length) && length >= 0 ? [{ id, person, start, length }] : [];
    });
    const message = { id, author, text: decodeXstring(child(item, "text")?.text ?? ""), date, parentId,
      mentions: mentions?.length ? mentions : undefined };
    messages.set(id, message);
    if (!parentId) {
      const address = excelAnnotationAddress(ref);
      const replies: CommentMessage[] = [];
      threads.set(id, {
        ri: address?.ri ?? -1,
        ci: address?.ci ?? -1,
        ref: ref ?? "",
        thread: { root: message, replies, resolved: done === "1" || done === "true" },
        replies,
      });
    }
  }
  for (const reply of messages.values()) {
    if (!reply.parentId) continue;
    let parent = reply.parentId;
    const visited = new Set([reply.id]);
    while (parent && !visited.has(parent)) {
      const thread = threads.get(parent);
      if (thread) {
        thread.replies.push(reply);
        break;
      }
      visited.add(parent);
      parent = messages.get(parent)?.parentId ?? "";
    }
  }
  return [...threads.values()].map(({ replies: _, ...entry }) => entry);
}

export function threadedCommentsXml(entries: readonly AnchoredComment[], people: Map<string, CommentAuthor>): string {
  const comments = entries.map(({ ref, thread }) =>
    commentXml(ref, thread.root, people, undefined, thread.resolved) + thread.replies.map((reply) =>
      commentXml(ref, reply, people, reply.parentId ?? thread.root.id)).join("")).join("");
  return `${XML}<ThreadedComments xmlns="${THREAD_NAMESPACE}">${comments}</ThreadedComments>`;
}

export function commentPeopleXml(people: ReadonlyMap<string, CommentAuthor>): string {
  const persons = [...people.values()].map((person) =>
    `<person id="${person.id}" displayName="${encodeXstring(person.name)}"${optional("userId", person.userId)}${optional("providerId", person.providerId)}/>`).join("");
  return `${XML}<personList xmlns="${THREAD_NAMESPACE}">${persons}</personList>`;
}

function commentXml(ref: string, message: CommentMessage, people: Map<string, CommentAuthor>, parentId?: string, resolved = false): string {
  people.set(message.author.id, message.author);
  const mentions = message.mentions?.map((mention) => {
    people.set(mention.person.id, mention.person);
    return `<mention mentionpersonId="${mention.person.id}" mentionId="${mention.id}" startIndex="${mention.start}" length="${mention.length}"/>`;
  }).join("");
  return `<threadedComment ref="${ref}" id="${message.id}" personId="${message.author.id}"${optional("dT", message.date)}${optional("parentId", parentId)}${resolved ? ' done="1"' : ""}>` +
    `<text>${encodeXstring(message.text)}</text>${mentions ? `<mentions>${mentions}</mentions>` : ""}</threadedComment>`;
}

export function legacyThreadText(thread: CellComment): string {
  return [thread.root, ...thread.replies].map(({ author, text }) => `${author.name}:\n${text}`).join("\n\n");
}

export function linkLegacyPlaceholders(xml: string, entries: readonly AnchoredComment[]): string {
  const threads = new Map(entries.map(({ ref, thread }, i) => [ref, { id: thread.root.id, authorId: i + 1 }]));
  const authors = [...threads.values()].map(({ id }) => `<author>tc=${id}</author>`).join("");
  return xml.replace("</authors>", `${authors}</authors>`).replace(/<comment\b([^>]*)>/g, (tag, attrs: string) => {
    const entry = threads.get(/\bref="([^"]+)"/.exec(attrs)?.[1] ?? "");
    return entry ? `<comment${attrs.replace(/\bauthorId="[^"]*"/, `authorId="${entry.authorId}"`)} uid="${entry.id}">` : tag;
  });
}

function optional(name: string, value?: string): string {
  return value === undefined ? "" : ` ${name}="${encodeXstring(value)}"`;
}

function encodeXstring(value: string): string {
  const escaped = value.replace(/_(?=x[\da-f]{4}_)/gi, "_x005F_")
    .replace(/[\u0000-\u0008\u000b\u000c\u000d\u000e-\u001f]/g,
      (char) => `_x${char.charCodeAt(0).toString(16).padStart(4, "0").toUpperCase()}_`);
  return xmlEscape(escaped);
}

function decodeXstring(value: string): string {
  return value.replace(/_x([\da-f]{4})_/gi, (_, hex: string) => String.fromCharCode(parseInt(hex, 16)));
}
