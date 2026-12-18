import { t } from "../../i18n/locale";
import type { FormatState, Workspace } from "../workspace/Workspace";
import { RibbonIcons, ribbonOutline } from "./RibbonIcons";
import { overflowRibbonMarkup } from "./RibbonOverflow";

const bubble = '<path d="M3.5 4.5h17v12h-9L6 21v-4.5H3.5z"/>';
const newComment = ribbonOutline(bubble + '<path d="M9 10h6m-3-3v6"/>');
const deleteComment = ribbonOutline(bubble + '<path d="m10 8 4 4m0-4-4 4"/>');
const previousComment = ribbonOutline(bubble + '<path d="M15 10H9m3-3-3 3 3 3"/>');
const nextComment = ribbonOutline(bubble + '<path d="M9 10h6m-3-3 3 3-3 3"/>');
const showComments = ribbonOutline(bubble + '<path d="M7 8h10M7 12h7"/>');
const statistics = ribbonOutline('<rect x="3.5" y="3.5" width="17" height="17" rx="1.5"/><path d="M4 8h16M8 17v-3m4 3v-6m4 6v-4"/>');
const note = ribbonOutline('<path d="M4 4.5h16v11l-5 5H4zM15 20.5v-5h5M7.5 9h9m-9 3.5h7"/>');
const protect = ribbonOutline('<path d="M13 19H4V4h16v6M4 8h16M4 13h8m-3-5v11m7-3v-2a2.5 2.5 0 0 1 5 0v2"/><rect x="14.5" y="16" width="8" height="6" rx="1"/>');
const lock = ribbonOutline('<rect x="5" y="10" width="14" height="11" rx="2"/><path d="M8 10V7a4 4 0 0 1 8 0v3m-4 4v3"/>');

export function reviewRibbonMarkup(): string {
  return overflowRibbonMarkup("review", `
    ${group(t("校对"), command("statistics", t("工作簿统计信息"), statistics))}
    ${group(t("批注"), `
      ${command("comment-new", t("新建批注"), newComment)}
      ${command("comment-delete", t("删除批注"), deleteComment)}
      ${command("comment-prev", t("上一条批注"), previousComment)}
      ${command("comment-next", t("下一条批注"), nextComment)}
      ${command("comments-show", t("显示批注"), showComments)}
    `)}
    ${group(t("注释"), `
      <div class="ho-sheet-drop">
        <button class="ho-home-menu-toggle ho-home-large" type="button" data-drop-toggle title="${t("注释")}" aria-expanded="false">
          ${note}<span>${t("注释")}</span>${RibbonIcons.chevron}
        </button>
        <div class="ho-sheet-border-menu">
          ${item("note-edit", t("新建注释"))}
          ${item("note-delete", t("删除注释"))}
          <hr>
          ${item("note-prev", t("上一条注释"))}
          ${item("note-next", t("下一条注释"))}
          <hr>
          ${item("note-show", t("显示注释"))}
          ${item("notes-all", t("显示所有注释"))}
        </div>
      </div>
    `)}
    ${group(t("保护"), command("protect-sheet", t("保护工作表"), protect) + command("protect-book", t("保护工作簿"), protect)
      + command("read-only", t("只读模式"), lock) + command("recommend-read-only", t("建议只读打开"), lock))}
  `);
}

export type CommentRibbonState = { canCreate: boolean; canDelete: boolean; hasComments: boolean; paneOpen: boolean };

export function syncReviewRibbon(
  host: HTMLElement, state: FormatState, notes?: ReturnType<Workspace["noteReviewState"]>, comments?: CommentRibbonState,
): void {
  const panel = host.querySelector(".ho-sheet-ribbon-review.is-on");
  if (!panel) return;
  const button = (command: string) => panel.querySelector<HTMLButtonElement>(`[data-act="review-${command}"]`)!;
  const readOnly = button("read-only");
  readOnly.classList.toggle("is-on", state.readOnly);
  readOnly.setAttribute("aria-pressed", String(state.readOnly));
  readOnly.disabled = state.writeReserved || state.hostReadOnly;
  readOnly.title = state.writeReserved ? t("此文件设置了修改密码，请在 Excel 中进行编辑")
    : state.hostReadOnly ? t("当前工作簿处于只读模式")
    : state.readOnly ? t("退出只读模式") : t("进入只读模式");
  const recommendation = button("recommend-read-only");
  recommendation.classList.toggle("is-on", state.readOnlyRecommended);
  recommendation.setAttribute("aria-pressed", String(state.readOnlyRecommended));
  recommendation.title = t("保存后建议以只读方式打开此工作簿");
  const sheet = button("protect-sheet");
  sheet.classList.toggle("is-on", state.sheetProtected);
  sheet.setAttribute("aria-pressed", String(state.sheetProtected));
  const sheetLabel = state.sheetProtected ? t("取消保护工作表") : t("保护工作表");
  sheet.querySelector("span")!.textContent = sheetLabel;
  sheet.disabled = state.templateLocked || state.sheetPasswordRequired;
  sheet.title = state.sheetPasswordRequired ? t("请在 Excel 中输入密码取消工作表保护") : sheetLabel;
  const protection = button("protect-book");
  protection.classList.toggle("is-on", state.structureProtected);
  protection.setAttribute("aria-pressed", String(state.structureProtected));
  const label = state.structureProtected ? t("取消保护工作簿") : t("保护工作簿");
  protection.querySelector("span")!.textContent = label;
  protection.disabled = state.templateLocked || state.structurePasswordRequired;
  protection.title = state.structurePasswordRequired ? t("工作簿结构使用密码保护，请在 Excel 中取消保护") : label;
  if (comments) {
    button("comment-new").disabled = !comments.canCreate;
    button("comment-delete").disabled = !comments.canDelete;
    button("comment-prev").disabled = !comments.hasComments;
    button("comment-next").disabled = !comments.hasComments;
    const show = button("comments-show");
    show.classList.toggle("is-on", comments.paneOpen);
    show.setAttribute("aria-pressed", String(comments.paneOpen));
    show.setAttribute("aria-controls", "comments-pane");
  }
  if (!notes) return;

  button("note-edit").textContent = state.selectionHasNote ? t("编辑注释") : t("新建注释");
  button("note-edit").disabled = !notes.canEditNote;
  button("note-delete").disabled = !state.selectionHasNote || !notes.canEditNote;
  button("note-prev").disabled = !notes.hasNotes;
  button("note-next").disabled = !notes.hasNotes;
  button("note-show").textContent = notes.showingNote ? t("隐藏注释") : t("显示注释");
  button("note-show").disabled = !state.selectionHasNote;
  button("notes-all").textContent = notes.showingAllNotes ? t("隐藏所有注释") : t("显示所有注释");
  button("notes-all").disabled = !notes.hasNotes && !notes.showingAllNotes;
}

function group(label: string, content: string): string {
  return `<section class="ho-sheet-group" aria-label="${label}"><div class="ho-sheet-group-body ho-home-horizontal">${content}</div></section>`;
}

function command(action: string, label: string, icon: string, caption = label): string {
  return `<button type="button" class="ho-home-command ho-home-large" data-act="review-${action}" title="${label}">${icon}<span>${caption}</span></button>`;
}

function item(action: string, label: string): string {
  return `<button type="button" data-act="review-${action}">${label}</button>`;
}
