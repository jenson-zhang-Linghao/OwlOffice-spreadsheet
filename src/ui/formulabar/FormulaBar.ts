import { mountLocalized, t } from "../../i18n/locale";
import type { Workspace } from "../workspace/Workspace";
import { isFormulaText } from "../../formula/formulaEdit";
import { ribbonOutline } from "../ribbon/RibbonIcons";

export function isFormulaBarExpandKey(event: KeyboardEvent): boolean {
  return event.ctrlKey && event.shiftKey && !event.altKey && (event.code === "KeyU" || event.key.toLowerCase() === "u");
}

export class FormulaBar {
  readonly el: HTMLElement;
  private readonly addr: HTMLInputElement;
  private readonly input: HTMLTextAreaElement;
  private readonly expand: HTMLButtonElement;
  private editing = false;
  private initialText?: string;
  private committing = false;

  constructor(host: HTMLElement, private readonly workspace: Workspace, openFunctionDialog: () => void) {
    this.el = host;
    host.classList.add("ho-sheet-formulabar");
    mountLocalized(host, () => {
      host.innerHTML = `
        <input class="ho-sheet-addr" aria-label="${t("编辑位置")}" readonly />
        <button class="ho-sheet-fx" type="button" aria-label="${t("插入函数")}" title="${t("插入函数")}">fx</button>
        <span class="ho-sheet-cache-hint" hidden title="${t("结果来自 Excel 缓存，可能已过期。")}">${t("未重算")}</span>
        <textarea id="ho-sheet-formula-input" class="ho-sheet-fx-input" rows="1" wrap="off"
          aria-label="${t("公式栏")}" spellcheck="false" autocomplete="off"></textarea>
        <button class="ho-sheet-fx-expand" type="button" aria-controls="ho-sheet-formula-input" aria-expanded="false">
          ${ribbonOutline('<path d="m6 9 6 6 6-6"/>')}
        </button>
      `;
    });
    this.addr = host.querySelector(".ho-sheet-addr")!;
    this.input = host.querySelector(".ho-sheet-fx-input")!;
    this.expand = host.querySelector(".ho-sheet-fx-expand")!;
    this.syncExpandButton();
    const fx = host.querySelector(".ho-sheet-fx")!;
    for (const button of [fx, this.expand]) button.addEventListener("mousedown", (event) => event.preventDefault());
    fx.addEventListener("click", () => {
      if (workspace.canEditCell()) openFunctionDialog();
      else workspace.onLockedEdit?.();
    });
    this.expand.addEventListener("click", this.toggleExpanded);
    workspace.formulaBarExpand = this.toggleExpanded;
    workspace.formulaBarCancel = () => { if (this.editing) this.cancel(); };
    this.input.addEventListener("focus", () => {
      if (this.workspace.formulaSession?.source !== "bar" && !this.workspace.canEditCell()) {
        this.input.blur();
        return;
      }
      if (!this.editing) this.initialText = this.input.value;
      this.editing = true;
      this.workspace.cancelCaptureFocus();
      if (!this.workspace.formulaSession && isFormulaText(this.input.value)) this.startSession();
    });
    this.input.addEventListener("mousedown", (event) => {
      event.stopPropagation();
      this.workspace.cancelCaptureFocus();
      if (this.workspace.formulaSession?.source !== "bar" && !this.workspace.canEditCell()) {
        this.workspace.onLockedEdit?.();
      }
    });
    this.input.addEventListener("input", () => {
      this.workspace.updateFormulaEdit(this.input.value, this.input.selectionStart ?? this.input.value.length);
    });
    for (const event of ["keyup", "click", "select"]) this.input.addEventListener(event, () => {
      if (this.editing) this.workspace.updateFormulaEdit(this.input.value, this.input.selectionStart);
    });
    workspace.formulaAssist.connect(this.input);
    this.input.addEventListener("keydown", (event) => {
      event.stopPropagation();
      if (event.defaultPrevented || event.isComposing || event.keyCode === 229) return;
      if (isFormulaBarExpandKey(event)) {
        event.preventDefault();
        this.toggleExpanded();
        return;
      }
      if (event.key === "F4" && this.workspace.lockFormulaReference(this.input.selectionStart)) {
        event.preventDefault();
        return;
      }
      if (event.key === "F2") {
        event.preventDefault();
        this.workspace.toggleFormulaMode();
        return;
      }
      if (event.key === "Enter") {
        event.preventDefault();
        if (event.altKey) {
          this.input.setRangeText("\n", this.input.selectionStart, this.input.selectionEnd, "end");
          if (!this.el.classList.contains("is-expanded")) this.toggleExpanded();
          this.input.dispatchEvent(new Event("input", { bubbles: true }));
        } else {
          this.commit(event.ctrlKey || event.metaKey ? "selection" : event.shiftKey ? "up" : "down");
        }
        return;
      }
      if (event.key === "Escape") {
        event.preventDefault();
        this.cancel();
        return;
      }
      if (event.key === "Tab") {
        event.preventDefault();
        this.commit(event.shiftKey ? "left" : "right");
        return;
      }
      if (event.key.startsWith("Arrow") && this.workspace.nudgeFormulaPoint(...arrowDelta(event))) {
        event.preventDefault();
      }
    });
    this.input.addEventListener("blur", (event) => {
      if (this.committing || !this.editing) {
        return;
      }
      if (event.relatedTarget instanceof HTMLElement && event.relatedTarget.closest(".ho-sheet-tabs, .ho-sheet-sheet-picker, .ho-sheet-formulabar, .ho-sheet-function-dialog")) return;
      window.setTimeout(() => {
        if (this.committing || !this.editing || document.activeElement === this.input) {
          return;
        }
        if (this.workspace.root.contains(document.activeElement) ||
          document.activeElement?.closest(".ho-sheet-function-dialog")) {
          return;
        }
        this.commit("none");
      }, 0);
    });
    this.workspace.formulaBarCommit = () => this.commitIfEditing();
    this.workspace.formulaBarApply = (text, cursor) => {
      // A draft transferred from the grid can already be mirrored in the bar.
      if (!this.editing) this.initialText = undefined;
      this.editing = true;
      this.input.value = text;
      const pos = Math.min(cursor, text.length);
      this.input.focus();
      this.input.setSelectionRange(pos, pos);
      this.workspace.formulaAssist.refresh(this.input);
    };
    this.sync();
  }

  private toggleExpanded = (): void => {
    if (this.el.hidden) {
      this.el.classList.add("is-expanded");
      this.workspace.setFormulaBarVisible(true);
    } else {
      this.el.classList.toggle("is-expanded");
    }
    this.syncExpandButton();
    this.workspace.formulaAssist.refresh(this.input);
  };

  private syncExpandButton(): void {
    const expanded = this.el.classList.contains("is-expanded");
    const label = expanded ? t("收起公式栏") : t("展开公式栏");
    this.expand.title = `${label} (Ctrl+Shift+U)`;
    this.expand.setAttribute("aria-label", label);
    this.expand.setAttribute("aria-expanded", String(expanded));
    this.input.rows = expanded ? 4 : 1;
    this.input.wrap = expanded ? "soft" : "off";
  }

  refreshLocale(): void {
    this.syncExpandButton();
    this.workspace.formulaAssist.refresh(this.input);
  }

  hasPendingEdit(): boolean {
    return this.editing && this.input.value !== this.initialText;
  }

  commitIfEditing(): boolean {
    return this.committing || !this.editing || this.commit("none");
  }

  private startSession(): void {
    const cursor = this.input.selectionStart ?? this.input.value.length;
    this.workspace.beginFormulaEdit("bar", this.input.value, cursor, "edit");
  }

  private cancel(): void {
    this.committing = true;
    this.editing = false;
    this.workspace.endFormulaEdit(true);
    this.input.blur();
    this.committing = false;
    this.sync();
    this.workspace.emitUi();
    this.workspace.focusCapture();
  }

  private commit(move: "down" | "up" | "right" | "left" | "none" | "selection"): boolean {
    if (this.committing) {
      return true;
    }
    this.committing = true;
    const text = this.input.value;
    this.editing = false;
    this.workspace.endFormulaEdit(true);
    this.input.blur();
    const applied = move === "selection" ? this.workspace.enterSelection(text)
      : text === this.initialText || (this.workspace.canEditCell() && this.workspace.setCellText(text));
    if (move !== "none" && move !== "selection") {
      const deltas = { right: [0, 1], left: [0, -1], down: [1, 0], up: [-1, 0] };
      const [dr, dc] = deltas[move];
      this.workspace.selection.move(dr, dc, this.workspace.sheet());
    }
    this.workspace.ensureVisible();
    this.workspace.render();
    this.committing = false;
    this.workspace.emitUi();
    this.workspace.focusCapture();
    return applied;
  }

  sync(): void {
    const state = this.workspace.formatState();
    this.addr.value = state.address;
    this.addr.title = state.address;
    const { ri, ci } = this.workspace.selection;
    const cell = this.workspace.sheet().getCell(ri, ci);
    this.el.querySelector<HTMLElement>(".ho-sheet-cache-hint")!.hidden = !cell?.cachedFormula || cell.cachedFormula !== cell.text;
    if (this.editing || this.committing || document.activeElement === this.input) {
      return;
    }
    this.input.value = state.formula;
    this.input.readOnly = !state.cellEditable;
  }
}

function arrowDelta(event: KeyboardEvent): [number, number, boolean] {
  if (event.key === "ArrowUp") {
    return [-1, 0, event.shiftKey];
  }
  if (event.key === "ArrowDown") {
    return [1, 0, event.shiftKey];
  }
  if (event.key === "ArrowLeft") {
    return [0, -1, event.shiftKey];
  }
  return [0, 1, event.shiftKey];
}
