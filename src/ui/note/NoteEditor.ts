import { mountLocalized, t } from "../../i18n/locale";
export class NoteEditor {
  readonly el: HTMLElement;
  private readonly textarea: HTMLTextAreaElement;
  private ri = 0;
  private ci = 0;
  private ignoreOutside = false;
  onSave?: (ri: number, ci: number, text: string) => void;
  onDelete?: (ri: number, ci: number) => void;

  constructor(private readonly overlayHost: HTMLElement = document.body) {
    this.el = document.createElement("div");
    this.el.className = "ho-sheet-note-editor";
    this.el.hidden = true;
    mountLocalized(this.el, () => {
      this.el.innerHTML = `
        <div class="ho-sheet-note-editor-title">${t("单元格注释")}</div>
        <textarea class="ho-sheet-note-editor-text" rows="5" spellcheck="false" placeholder="${t("输入注释")}"></textarea>
        <div class="ho-sheet-note-editor-actions">
          <button type="button" data-act="delete">${t("删除")}</button>
          <span class="ho-sheet-note-editor-spacer"></span>
          <button type="button" data-act="cancel">${t("取消")}</button>
          <button type="button" class="is-primary" data-act="ok">${t("确定")}</button>
        </div>
      `;
    });
    this.textarea = this.el.querySelector("textarea")!;
    this.el.addEventListener("mousedown", (event) => event.stopPropagation());
    this.el.addEventListener("click", this.onClick);
    this.textarea.addEventListener("keydown", this.onKey);
    document.addEventListener("mousedown", this.onDocument);
  }

  get open(): boolean {
    return !this.el.hidden;
  }

  get anchor(): { ri: number; ci: number } | undefined {
    return this.open ? { ri: this.ri, ci: this.ci } : undefined;
  }

  show(ri: number, ci: number, text: string, left: number, top: number): void {
    this.ri = ri;
    this.ci = ci;
    this.textarea.value = text;
    this.el.querySelector<HTMLButtonElement>("[data-act=delete]")!.hidden = !text;
    this.el.hidden = false;
    this.overlayHost.append(this.el);
    this.move(left, top);
    this.ignoreOutside = true;
    window.setTimeout(() => {
      this.ignoreOutside = false;
      this.textarea.focus();
      this.textarea.setSelectionRange(this.textarea.value.length, this.textarea.value.length);
    }, 0);
  }

  move(left: number, top: number): void {
    this.el.style.left = `${Math.max(4, Math.min(left, window.innerWidth - this.el.offsetWidth - 4))}px`;
    this.el.style.top = `${Math.max(4, Math.min(top, window.innerHeight - this.el.offsetHeight - 4))}px`;
  }

  hide(): void {
    this.el.hidden = true;
    this.el.remove();
  }

  destroy(): void {
    document.removeEventListener("mousedown", this.onDocument);
    this.hide();
  }

  private onClick = (event: MouseEvent): void => {
    const button = (event.target as HTMLElement).closest<HTMLElement>("[data-act]");
    const act = button?.dataset.act;
    if (act === "ok") {
      this.onSave?.(this.ri, this.ci, this.textarea.value);
      this.hide();
    } else if (act === "cancel") {
      this.hide();
    } else if (act === "delete") {
      this.onDelete?.(this.ri, this.ci);
      this.hide();
    }
  };

  private onKey = (event: KeyboardEvent): void => {
    if (event.key === "Escape") {
      event.preventDefault();
      this.hide();
    }
    if (event.key === "Enter" && (event.metaKey || event.ctrlKey)) {
      event.preventDefault();
      this.onSave?.(this.ri, this.ci, this.textarea.value);
      this.hide();
    }
  };

  private onDocument = (event: MouseEvent): void => {
    if (this.ignoreOutside || this.el.hidden || this.el.contains(event.target as Node)) {
      return;
    }
    this.onSave?.(this.ri, this.ci, this.textarea.value);
    this.hide();
  };
}
