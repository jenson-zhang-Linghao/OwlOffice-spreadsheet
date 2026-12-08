import { getLocale, mountLocalized, t, type Locale } from "../../i18n/locale";
import {
  commentGuid, normalizeCommentGuid, type AnchoredComment, type CellComment, type CommentAuthor, type CommentMessage,
} from "../../model/CellComment";
import type { Sheet } from "../../model/Sheet";
import { xy2expr } from "../../shared/alphabet";
import { ribbonOutline } from "../ribbon/RibbonIcons";
import type { Workspace } from "../workspace/Workspace";

const AUTHOR_KEY = "hump-office:comment-author";
const closeIcon = ribbonOutline('<path d="m6 6 12 12M18 6 6 18"/>');

type Draft = {
  ri: number;
  ci: number;
  rootId?: string;
  edit?: CommentMessage;
  text: string;
};

export class CommentsPane {
  private readonly list: HTMLElement;
  private readonly sheetName: HTMLElement;
  private readonly create: HTMLButtonElement;
  private readonly drafts = new WeakMap<Sheet, Draft>();
  private author = localAuthor();
  private rendered?: { sheet: Sheet; entries: AnchoredComment[]; active: string; draft?: Draft; editable: boolean };

  constructor(readonly el: HTMLElement, private readonly workspace: Workspace) {
    el.className = "ho-sheet-comments-pane";
    el.hidden = true;
    mountLocalized(el, () => {
      el.setAttribute("aria-label", t("批注"));
      el.innerHTML = `
        <header><h2>${t("批注")}</h2><button type="button" data-close title="${t("关闭批注")}" aria-label="${t("关闭批注")}">${closeIcon}</button></header>
        <div class="ho-sheet-comments-tools"><span data-sheet-name></span><button type="button" data-new>${t("新建批注")}</button></div>
        <div class="ho-sheet-comments-list"></div>
      `;
    });
    this.list = el.querySelector(".ho-sheet-comments-list")!;
    this.sheetName = el.querySelector("[data-sheet-name]")!;
    this.create = el.querySelector("[data-new]")!;
    this.create.addEventListener("click", () => this.open(true));
    el.querySelector("[data-close]")!.addEventListener("click", () => this.close());
    el.addEventListener("keydown", (event) => {
      if (event.key === "Escape" && !event.defaultPrevented) {
        event.preventDefault();
        this.close();
      }
    });
  }

  get visible(): boolean {
    return !this.el.hidden;
  }

  open(compose = false): void {
    this.workspace.cancelCaptureFocus();
    this.el.hidden = false;
    if (compose) {
      const { ri, ci, allowCreate } = this.workspace.commentSelection();
      if (allowCreate) {
        const sheet = this.workspace.sheet();
        const prior = this.drafts.get(sheet);
        if (prior?.ri !== ri || prior.ci !== ci || prior.rootId) {
          this.drafts.set(sheet, { ri, ci, text: "" });
        }
      }
    }
    this.sync();
    if (compose) this.list.querySelector<HTMLTextAreaElement>("textarea")?.focus();
    else this.revealSelection();
    this.workspace.emitUi();
  }

  close(): void {
    this.el.hidden = true;
    this.workspace.emitUi();
    this.workspace.focusCapture();
  }

  toggle(): void {
    if (this.visible) this.close();
    else this.open();
  }

  refreshLocale(): void {
    const scrollTop = this.list.scrollTop;
    this.rendered = undefined;
    this.sync();
    this.list.scrollTop = scrollTop;
  }

  sync(): void {
    if (!this.visible) return;
    const sheet = this.workspace.sheet();
    const entries = this.workspace.commentsOnSheet();
    const selected = this.workspace.commentSelection();
    const active = xy2expr(selected.ci, selected.ri);
    const editable = !sheet.protected && !this.workspace.isFillLocked() && !this.workspace.isReadOnly();
    let draft = this.drafts.get(sheet);
    if (draft?.rootId) {
      const anchor = entries.find(({ thread }) => thread.root.id === draft?.rootId);
      if (anchor && !anchor.thread.resolved) {
        if (draft.ri !== anchor.ri || draft.ci !== anchor.ci) {
          draft = { ...draft, ri: anchor.ri, ci: anchor.ci };
          this.drafts.set(sheet, draft);
        }
      } else {
        this.drafts.delete(sheet);
        draft = undefined;
      }
    }
    this.create.disabled = !selected.allowCreate;
    this.sheetName.textContent = sheet.name;
    const prior = this.rendered;
    if (prior?.sheet === sheet && prior.entries === entries && prior.active === active &&
      prior.draft === draft && prior.editable === editable) return;
    this.rendered = { sheet, entries, active, editable, draft };
    const visibleDraft = sheet.protected || this.workspace.isReadOnly() ? undefined : draft;
    const items = entries.map((entry) => this.threadCard(sheet, entry, active, visibleDraft));
    if (visibleDraft && !visibleDraft.rootId) items.unshift(this.composer(sheet, visibleDraft));
    if (!items.length) {
      const empty = document.createElement("p");
      empty.className = "ho-sheet-comments-empty";
      empty.textContent = t("当前工作表还没有批注。");
      items.push(empty);
    }
    if (prior?.sheet !== sheet) this.list.scrollTop = 0;
    this.list.replaceChildren(...items);
  }

  private revealSelection(): void {
    this.list.querySelector(".ho-sheet-comment-card.is-selected")?.scrollIntoView({ block: "nearest" });
  }

  private threadCard(sheet: Sheet, entry: AnchoredComment, active: string, draft?: Draft): HTMLElement {
    const { ri, ci, ref, thread } = entry;
    const editAllowed = !sheet.protected && this.workspace.canEditCell(ri, ci);
    const article = document.createElement("article");
    article.className = "ho-sheet-comment-card";
    article.classList.toggle("is-selected", ref === active);
    article.dataset.commentRef = ref;
    const header = document.createElement("div");
    header.className = "ho-sheet-comment-address";
    header.append(button(ref, () => {
      this.workspace.selectCommentCell(ri, ci);
      this.list.querySelector<HTMLButtonElement>(`[data-comment-ref="${ref}"] .ho-sheet-comment-address button`)?.focus();
    }, t("转到单元格 {0}", ref)));
    if (thread.resolved) {
      const resolved = document.createElement("span");
      resolved.textContent = t("已解决");
      header.append(resolved);
    }
    article.append(header);
    article.append(this.message(sheet, entry, thread.root, editAllowed));
    for (const reply of thread.replies) article.append(this.message(sheet, entry, reply, editAllowed));
    if (editAllowed) {
      const actions = document.createElement("div");
      actions.className = "ho-sheet-comment-actions";
      if (!thread.resolved) actions.append(button(t("回复"), () => this.startDraft(sheet, entry)));
      actions.append(
        button(thread.resolved ? t("重新打开") : t("解决讨论"), () =>
          this.workspace.updateComment(sheet, ri, ci, thread, { ...thread, resolved: !thread.resolved })),
        button(t("删除批注"), () => this.workspace.updateComment(sheet, ri, ci, thread)),
      );
      article.append(actions);
    }
    if (draft?.rootId === thread.root.id) article.append(this.composer(sheet, draft, thread));
    return article;
  }

  private message(sheet: Sheet, entry: AnchoredComment, post: CommentMessage, editAllowed: boolean): HTMLElement {
    const message = document.createElement("div");
    message.className = "ho-sheet-comment-message";
    const header = document.createElement("div");
    header.className = "ho-sheet-comment-message-heading";
    const name = document.createElement("strong");
    name.textContent = post.author.name;
    header.append(name);
    if (post.date) {
      const date = document.createElement("time");
      const localized = formatDate(post.date);
      if (localized) {
        date.dateTime = post.date;
        date.textContent = localized;
        header.append(date);
      }
    }
    const text = document.createElement("p");
    text.textContent = post.text;
    message.append(header, text);
    if (editAllowed && !entry.thread.resolved && post.author.id === this.author?.id) {
      const controls = document.createElement("div");
      controls.className = "ho-sheet-comment-actions";
      controls.append(button(t("编辑"), () => this.startDraft(sheet, entry, post), t("编辑 {0} 的消息", post.author.name)));
      const thread = entry.thread;
      if (post.id !== thread.root.id) {
        controls.append(button(t("删除回复"), () => this.workspace.updateComment(sheet, entry.ri, entry.ci, thread, {
          ...thread,
          replies: thread.replies.filter((reply) => reply.id !== post.id).map((reply) =>
            reply.parentId === post.id ? { ...reply, parentId: post.parentId ?? thread.root.id } : reply),
        })));
      }
      message.append(controls);
    }
    return message;
  }

  private startDraft(sheet: Sheet, entry: AnchoredComment, edit?: CommentMessage): void {
    const { ri, ci, thread } = entry;
    this.drafts.set(sheet, { ri, ci, rootId: thread.root.id, edit, text: edit?.text ?? "" });
    this.sync();
    this.list.querySelector<HTMLTextAreaElement>("textarea")?.focus();
  }

  private composer(sheet: Sheet, draft: Draft, thread?: CellComment): HTMLFormElement {
    const ref = xy2expr(draft.ci, draft.ri);
    const form = document.createElement("form");
    form.className = "ho-sheet-comment-composer";
    const title = thread ? (draft.edit ? t("编辑消息") : t("添加回复")) : t("{0} · 新建批注", ref);
    const label = document.createElement("label");
    label.textContent = title;
    const input = document.createElement("textarea");
    input.rows = 3;
    input.required = true;
    input.maxLength = 32767;
    input.value = draft.text;
    input.addEventListener("input", () => { draft.text = input.value; input.setCustomValidity(""); });
    label.append(input);
    const authorInput = document.createElement("input");
    if (!this.author) {
      const byline = document.createElement("label");
      byline.textContent = t("批注署名");
      authorInput.value = t("本地用户");
      authorInput.maxLength = 80;
      authorInput.required = true;
      byline.append(authorInput);
      form.append(byline);
    }
    const footer = document.createElement("div");
    footer.className = "ho-sheet-comment-actions";
    const cancel = button(t("取消"), () => {
      this.drafts.delete(sheet);
      this.sync();
      this.revealSelection();
    });
    const submit = document.createElement("button");
    submit.type = "submit";
    submit.textContent = draft.edit ? t("保存") : t("发布");
    submit.disabled = !this.workspace.canEditCell(draft.ri, draft.ci);
    footer.append(cancel, submit);
    form.append(label, footer);
    input.addEventListener("keydown", (event) => {
      if (event.key === "Enter" && (event.ctrlKey || event.metaKey) && !event.isComposing) {
        event.preventDefault();
        form.requestSubmit();
      }
    });
    form.addEventListener("submit", (event) => {
      event.preventDefault();
      const text = input.value.trim();
      if (!text) {
        input.setCustomValidity(t("请输入批注内容。"));
        input.reportValidity();
        return;
      }
      const name = authorInput.value.trim();
      if (!this.author && !name) {
        authorInput.focus();
        return;
      }
      const author = this.author ?? { id: commentGuid(), name, providerId: "None", userId: name };
      const edited = draft.edit;
      if (edited && edited.author.id !== author.id) return;
      const post: CommentMessage = edited
        ? { ...edited, text, mentions: text === edited.text ? edited.mentions : undefined }
        : { id: commentGuid(), author, text, date: new Date().toISOString(), parentId: thread?.root.id };
      const next: CellComment = !thread ? { root: post, replies: [], resolved: false }
        : edited?.id === thread.root.id ? { ...thread, root: post }
          : { ...thread, replies: edited ? thread.replies.map((entry) => entry.id === edited.id ? post : entry) : [...thread.replies, post] };

      const previousAuthor = this.author;
      this.author = author;
      this.drafts.delete(sheet);
      if (!this.workspace.updateComment(sheet, draft.ri, draft.ci, thread, next)) {
        this.author = previousAuthor;
        this.drafts.set(sheet, draft);
        input.setCustomValidity(t("批注已发生变化，请取消后重试。"));
        input.reportValidity();
        return;
      }
      if (!previousAuthor) {
        try { localStorage.setItem(AUTHOR_KEY, JSON.stringify(author)); } catch { /* Session signature stays available. */ }
      }
      this.revealSelection();
    });
    return form;
  }
}

function button(label: string, click: () => void, title?: string): HTMLButtonElement {
  const element = document.createElement("button");
  element.type = "button";
  element.textContent = label;
  if (title) element.setAttribute("aria-label", title);
  element.addEventListener("click", click);
  return element;
}

function localAuthor(): CommentAuthor | undefined {
  try {
    const data = JSON.parse(localStorage.getItem(AUTHOR_KEY) ?? "null");
    const id = normalizeCommentGuid(data?.id);
    return id && typeof data.name === "string" && data.name.trim()
      ? { id, name: data.name, providerId: "None", userId: data.name } : undefined;
  } catch {
    return undefined;
  }
}

const dateFormats: Record<Locale, Intl.DateTimeFormat> = {
  "zh-CN": new Intl.DateTimeFormat("zh-CN", { dateStyle: "short", timeStyle: "short" }),
  en: new Intl.DateTimeFormat("en", { dateStyle: "short", timeStyle: "short" }),
};

function formatDate(raw: string): string {
  const date = new Date(/(?:Z|[+-]\d\d:\d\d)$/i.test(raw) ? raw : raw + "Z");
  return Number.isFinite(date.getTime()) ? dateFormats[getLocale()].format(date) : "";
}
