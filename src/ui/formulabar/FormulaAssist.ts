import { t } from "../../i18n/locale";
import { formulaArgumentHint, formulaSuggestions } from "../../formula/formulaAssistance";

const popupId = "ho-formula-suggestions";
const hintId = "ho-formula-arguments";

export class FormulaAssist {
  private readonly popup = document.createElement("div");
  private readonly measure = document.createElement("canvas").getContext("2d");
  private field?: HTMLTextAreaElement;
  private choices?: ReturnType<typeof formulaSuggestions>;
  private signature?: ReturnType<typeof formulaArgumentHint>;
  private selected = 0;
  private contextKey = "";
  private dismissedKey?: string;
  private composing = false;

  constructor(private readonly overlayHost: HTMLElement = document.body) {
    this.popup.className = "ho-sheet-formula-assist";
    this.popup.addEventListener("mousedown", (event) => event.preventDefault());
    this.popup.addEventListener("click", (event) => {
      const option = (event.target as HTMLElement).closest<HTMLElement>("[data-formula-option]");
      if (option) this.accept(Number(option.dataset.formulaOption));
    });
  }

  connect(field: HTMLTextAreaElement): void {
    for (const event of ["input", "focus", "keyup", "click", "select", "scroll"]) {
      field.addEventListener(event, () => this.refresh(field));
    }
    field.addEventListener("blur", () => { if (this.field === field) this.hide(); });
    field.addEventListener("compositionstart", () => {
      this.composing = true;
      this.hide();
    });
    field.addEventListener("compositionend", () => {
      this.composing = false;
      this.refresh(field);
    });
    field.addEventListener("keydown", this.onKey, true);
  }

  refresh(field: HTMLTextAreaElement): void {
    if (this.composing || field !== document.activeElement) return;
    const { value, selectionStart, selectionEnd } = field;
    const key = `${selectionStart}:${selectionEnd}:${value}`;
    if (field === this.field && key === this.contextKey) {
      this.place(field);
      return;
    }
    const changedField = field !== this.field;
    this.hide();
    this.field = field;
    this.contextKey = key;
    if (changedField || this.dismissedKey !== key) this.dismissedKey = undefined;
    this.choices = selectionStart !== selectionEnd || this.dismissedKey === key ? undefined : formulaSuggestions(value, selectionStart);
    this.signature = formulaArgumentHint(value, selectionStart);
    this.selected = 0;
    this.render();
  }

  hide(): void {
    this.field?.removeAttribute("aria-activedescendant");
    this.field?.removeAttribute("aria-controls");
    this.field?.removeAttribute("aria-autocomplete");
    this.field?.removeAttribute("aria-describedby");
    this.popup.remove();
    this.field = undefined;
    this.choices = undefined;
    this.signature = undefined;
  }

  private onKey = (event: KeyboardEvent): void => {
    if (event.defaultPrevented || event.isComposing || this.composing || event.altKey || event.ctrlKey || event.metaKey
      || !this.choices?.items.length || this.field !== event.currentTarget) return;
    if (event.key === "Tab" && !event.shiftKey) {
      event.preventDefault();
      this.accept(this.selected);
    } else if (event.key === "Escape") {
      event.preventDefault();
      this.dismissedKey = this.contextKey;
      this.choices = undefined;
      this.render();
    } else if (!event.shiftKey && (event.key === "ArrowUp" || event.key === "ArrowDown")) {
      event.preventDefault();
      const length = this.choices.items.length;
      this.selected = (this.selected + length + (event.key === "ArrowDown" ? 1 : -1)) % length;
      this.selectOption(true);
    }
  };

  private accept(index: number): void {
    const field = this.field;
    const choices = this.choices;
    const item = choices?.items[index];
    if (!field || !choices || !item) return;
    const opening = field.value.slice(choices.end).match(/^\s*\(/)?.[0];
    field.setRangeText(opening ? item.name : `${item.name}()`, choices.start, choices.end, "end");
    const cursor = choices.start + item.name.length + (opening?.length ?? 1);
    field.setSelectionRange(cursor, cursor);
    field.dispatchEvent(new Event("input", { bubbles: true }));
  }

  private render(): void {
    const field = this.field;
    if (!field) return;
    field.removeAttribute("aria-controls");
    field.removeAttribute("aria-activedescendant");
    field.removeAttribute("aria-autocomplete");
    field.removeAttribute("aria-describedby");
    this.popup.replaceChildren();
    if (this.signature) {
      const hint = document.createElement("div");
      hint.className = "ho-sheet-formula-arguments";
      hint.id = hintId;
      hint.append(`${this.signature.name}(`);
      const { args, active } = this.signature;
      args.forEach((argument, index) => {
        if (index) hint.append(", ");
        const item = document.createElement(index === active ? "strong" : "span");
        item.textContent = argument;
        hint.append(item);
      });
      hint.append(")");
      this.popup.append(hint);
      field.setAttribute("aria-describedby", hintId);
    }
    if (this.choices) {
      const list = document.createElement("div");
      list.id = popupId;
      list.setAttribute("role", "listbox");
      list.setAttribute("aria-label", t("函数建议"));
      for (const [index, { name, label }] of this.choices.items.entries()) {
        const item = document.createElement("div");
        item.id = `${popupId}-${index}`;
        item.dataset.formulaOption = String(index);
        item.setAttribute("role", "option");
        const detail = document.createElement("span");
        detail.textContent = t(label);
        item.append(name, detail);
        list.append(item);
      }
      this.popup.append(list);
      field.setAttribute("aria-controls", popupId);
      field.setAttribute("aria-autocomplete", "list");
      this.selectOption();
    }
    if (!this.popup.childElementCount) {
      this.popup.remove();
      return;
    }
    this.overlayHost.append(this.popup);
    this.place(field);
  }

  private selectOption(scroll = false): void {
    for (const item of this.popup.querySelectorAll<HTMLElement>("[data-formula-option]")) {
      const active = Number(item.dataset.formulaOption) === this.selected;
      item.setAttribute("aria-selected", String(active));
      if (active) {
        this.field?.setAttribute("aria-activedescendant", item.id);
        if (scroll) item.scrollIntoView({ block: "nearest" });
      }
    }
  }

  private place(field: HTMLTextAreaElement): void {
    if (!this.popup.isConnected) return;
    const rect = field.getBoundingClientRect();
    const style = getComputedStyle(field);
    const line = field.value.slice(0, field.selectionStart).split("\n").at(-1) ?? "";
    if (this.measure) this.measure.font = style.font;
    const offset = (this.measure?.measureText(line).width ?? 0) + (parseFloat(style.paddingLeft) || 0) - field.scrollLeft;
    const x = Math.max(rect.left, Math.min(rect.right - 8, rect.left + offset));
    this.popup.style.left = `${Math.max(8, Math.min(x, innerWidth - this.popup.offsetWidth - 8))}px`;
    const below = rect.bottom + 3;
    this.popup.style.top = `${below + this.popup.offsetHeight <= innerHeight - 8 ? below : Math.max(8, rect.top - this.popup.offsetHeight - 3)}px`;
  }
}
