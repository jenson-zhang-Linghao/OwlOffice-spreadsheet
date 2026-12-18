import { t } from "../../i18n/locale";
import {
  commitFilterSelection,
  FILTER_FAIL,
  FILTER_NONE,
  FILTER_NONE_LABEL,
  FILTER_PASS,
  FILTER_PRI_NONE,
  FILTER_PRI_NONE_LABEL,
  FILTER_SHAPE_NONE,
  FILTER_SHAPE_NONE_LABEL,
  normalizeBadgeFilterValue,
  parsePriorityFilterToken,
  parseShapeFilterToken,
  type FilterColumnItems,
  type FilterValueItem,
} from "../../model/AutoFilter";
import {
  PRIORITY_COLORS,
  SHAPE_LABELS,
  SHAPE_MARK_COLOR,
  VERDICT_COLORS,
  VERDICT_LABELS,
  type CellPriorityMark,
  type CellVerdictMark,
} from "../../model/CellMarks";
import { shapeIconSvg, verdictIconSvg } from "../ribbon/MarkPalette";

export class FilterDropdown {
  readonly el: HTMLElement;
  private ci = 0;
  private sort: "asc" | "desc" | undefined;
  private items: FilterColumnItems = { verdicts: [], priorities: [], shapes: [], values: [] };
  private selected = new Set<string>();
  private ignoreOutside = false;
  private anchorTop = 0;
  private originalSort?: "asc" | "desc";
  private body!: HTMLElement;
  private search!: HTMLInputElement;
  private add!: HTMLInputElement;
  private matches: FilterValueItem[] = [];
  private results?: Set<string>;
  private shown = 0;
  private valuesDirty = false;
  private iconsDirty = false;
  onOk?: (ci: number, order: "asc" | "desc" | undefined | null, values?: string[]) => void;
  onCustom?: (ci: number) => void;
  onClose?: () => void;

  constructor(private readonly overlayHost: HTMLElement = document.body) {
    this.el = document.createElement("div");
    this.el.className = "ho-sheet-sort-filter";
    this.el.hidden = true;
    this.el.addEventListener("mousedown", (event) => event.stopPropagation());
    this.el.addEventListener("click", this.onClick);
    this.el.addEventListener("keydown", this.onKey);
    document.addEventListener("mousedown", this.onDocument);
  }

  set(
    ci: number,
    items: FilterColumnItems,
    selected: string[] | undefined,
    sort: "asc" | "desc" | undefined,
    filtered = !!selected?.length,
  ): void {
    this.ci = ci;
    this.originalSort = this.sort = sort;
    this.items = items;
    this.selected = restoreSelection(items, selected);
    this.valuesDirty = false;
    this.iconsDirty = false;
    this.render(filtered);
  }

  show(left: number, top: number): void {
    this.el.hidden = false;
    this.overlayHost.append(this.el);
    const pad = 8;
    const maxHeight = Math.max(0, window.innerHeight - pad * 2);
    this.el.style.maxHeight = `${maxHeight}px`;
    const width = this.el.offsetWidth || 300;
    this.el.style.left = Math.max(pad, Math.min(left, window.innerWidth - width - pad)) + "px";
    this.anchorTop = Math.max(top, pad);
    this.fitVertically();
    this.search.focus({ preventScroll: true });
    this.ignoreOutside = true;
    window.setTimeout(() => {
      this.ignoreOutside = false;
    }, 0);
  }

  private fitVertically(): void {
    const bottom = window.innerHeight - 8 - this.el.offsetHeight;
    this.el.style.top = Math.max(8, Math.min(this.anchorTop, bottom)) + "px";
  }

  destroy(): void {
    document.removeEventListener("mousedown", this.onDocument);
    this.hide();
  }

  hide(): void {
    this.el.hidden = true;
    this.el.remove();
    this.items = { verdicts: [], priorities: [], shapes: [], values: [] };
    this.matches = [];
    this.results = undefined;
    this.selected.clear();
  }

  private render(filtered: boolean): void {
    const section = (title: string, items: FilterColumnItems["verdicts"]) => {
      const available = items.filter(item => item.count > 0);
      if (available.length < 2) return "";
      return listSection(title, available.map(item => listItem(item.key, item.count, this.selected.has(item.key))));
    };
    this.el.innerHTML = `
      <button type="button" class="ho-sheet-sort-item${this.sort === "asc" ? " is-on" : ""}" data-sort="asc">${t("升序")}</button>
      <button type="button" class="ho-sheet-sort-item${this.sort === "desc" ? " is-on" : ""}" data-sort="desc">${t("降序")}</button>
      <button type="button" class="ho-sheet-sort-item" data-act="clear-column" ${filtered ? "" : "disabled"}>${t("清除该列筛选")}</button>
      <button type="button" class="ho-sheet-sort-item" data-act="custom-filter">${t("条件筛选")}…</button>
      <div class="ho-sheet-sort-split"></div>
      ${section(t("对错标志"), this.items.verdicts)}
      ${section(t("优先级图标"), this.items.priorities)}
      ${section(t("标记图标"), this.items.shapes)}
      <input type="search" class="ho-sheet-filter-search" placeholder="${t("搜索")}" aria-label="${t("搜索筛选值")}" autocomplete="off">
      <div class="ho-sheet-filter">
        <div class="ho-sheet-filter-head">
          <span class="ho-sheet-filter-count" aria-live="polite"></span>
          <div class="ho-sheet-filter-toggles">
            <button type="button" data-act="select-all">${t("全选")}</button>
            <button type="button" data-act="clear-all">${t("取消全选")}</button>
          </div>
        </div>
        <div class="ho-sheet-filter-body"></div>
      </div>
      <label class="ho-sheet-filter-add" hidden><input type="checkbox">${t("将当前所选内容添加到筛选器")}</label>
      <div class="ho-sheet-filter-actions">
        <button type="button" data-act="cancel">${t("取消")}</button>
        <button type="button" class="is-primary" data-act="ok">${t("确定")}</button>
      </div>
    `;
    this.body = this.el.querySelector(".ho-sheet-filter-body")!;
    this.search = this.el.querySelector("input[type=search]")!;
    this.add = this.el.querySelector("input[type=checkbox]")!;
    this.search.oninput = () => {
      this.searchValues();
      this.fitVertically();
    };
    this.body.onscroll = () => {
      if (this.body.scrollTop + this.body.clientHeight >= this.body.scrollHeight - 32) this.appendPage();
    };
    this.searchValues();
  }

  // Search has a separate selection so clearing the query restores pending checks.
  private searchValues(): void {
    const query = this.search.value.toLowerCase();
    this.matches = query ? this.items.values.filter(item => (item.key || t("空白")).toLowerCase().includes(query))
      : this.items.values;
    this.results = query ? new Set(this.matches.map(item => item.key)) : undefined;
    const previous = this.items.values.some(item => !this.selected.has(item.key));
    this.add.parentElement!.hidden = !query || !previous;
    if (!query) this.add.checked = false;
    this.body.scrollTop = 0;
    this.body.replaceChildren();
    this.shown = 0;
    if (!this.matches.length) {
      const empty = document.createElement("div");
      empty.className = "ho-sheet-filter-empty";
      empty.textContent = t("未找到匹配项");
      this.body.append(empty);
    } else this.appendPage();
    this.syncChecks();
  }

  private appendPage(): void {
    if (this.shown >= this.matches.length) return;
    this.body.querySelector('[data-act="more"]')?.remove();
    const page = this.matches.slice(this.shown, this.shown + 100);
    const selected = this.results ?? this.selected;
    this.shown += page.length;
    this.body.insertAdjacentHTML("beforeend", page.map(item => valueItem(item, selected.has(item.key))).join(""));
    if (this.shown < this.matches.length) {
      this.body.insertAdjacentHTML("beforeend", `<button type="button" data-act="more">${t("加载更多")}</button>`);
    }
  }

  private finish(): void {
    this.hide();
    this.onClose?.();
  }

  private onKey = (event: KeyboardEvent): void => {
    event.stopPropagation();
    if (event.isComposing || event.keyCode === 229) return;
    if (event.key === "Escape") {
      event.preventDefault();
      this.finish();
    } else if (event.key === "Enter" && event.target === this.search) {
      event.preventDefault();
      this.el.querySelector<HTMLButtonElement>('[data-act="ok"]')!.click();
    } else if (event.key === "ArrowDown" || event.key === "ArrowUp") {
      const target = event.target as HTMLElement;
      if (target !== this.search && !this.body.contains(target)) return;
      event.preventDefault();
      if (event.key === "ArrowUp") {
        const previous = target.previousElementSibling;
        (previous instanceof HTMLButtonElement ? previous : this.search).focus();
      } else {
        if (target.nextElementSibling?.hasAttribute("data-act") && target !== this.search) this.appendPage();
        const next = target === this.search ? this.body.querySelector("button") : target.nextElementSibling;
        if (next instanceof HTMLButtonElement) next.focus();
      }
    }
  };

  private onClick = (event: Event): void => {
    const target = (event.target as HTMLElement).closest<HTMLButtonElement>("button");
    if (!target || target.disabled) return;
    if (target.dataset.sort) {
      const next = target.dataset.sort as "asc" | "desc";
      this.sort = this.sort === next ? undefined : next;
      this.el.querySelectorAll("[data-sort]").forEach((item) => {
        item.classList.toggle("is-on", item.getAttribute("data-sort") === this.sort);
      });
      return;
    }
    const action = target.dataset.act;
    if (action === "more") {
      const last = target.previousElementSibling;
      this.appendPage();
      if (last?.nextElementSibling instanceof HTMLElement) last.nextElementSibling.focus();
      return;
    }
    if (action === "custom-filter") {
      this.hide();
      this.onCustom?.(this.ci);
      return;
    }
    if (action === "clear-column") {
      this.onOk?.(this.ci, null, []);
      return this.finish();
    }
    if (action === "select-all" || action === "clear-all") {
      const selected = this.results ?? this.selected;
      for (const item of this.matches) {
        if (action === "select-all") selected.add(item.key);
        else selected.delete(item.key);
      }
      if (!this.results) this.valuesDirty = true;
      this.syncChecks();
      return;
    }
    if (target.dataset.value !== undefined) {
      this.toggleValue(target.dataset.value, this.body.contains(target));
      return;
    }
    if (action === "ok") {
      const changed = !!this.results || this.valuesDirty || this.iconsDirty;
      const order = this.sort === this.originalSort ? null : this.sort;
      if (changed || order !== null) {
        const selected = new Set(this.selected);
        if (this.results) {
          if (!this.add.checked) for (const item of this.items.values) selected.delete(item.key);
          for (const key of this.results) selected.add(key);
        }
        const values = changed ? commitFilterSelection([...selected], this.groupKeys(), {
          values: this.valuesDirty || !!this.results, icons: this.iconsDirty,
        }) : undefined;
        this.onOk?.(this.ci, order, values);
      }
      this.finish();
    } else if (action === "cancel") this.finish();
  };

  private toggleValue(value: string, inValues: boolean): void {
    const selected = inValues && this.results ? this.results : this.selected;
    if (inValues) {
      if (!this.results) this.valuesDirty = true;
    } else {
      this.iconsDirty = true;
      const group = this.groupKeys().find(keys => keys.includes(value));
      if (group && group.length > 1 && group.every(key => selected.has(key))) {
        for (const key of group) selected.delete(key);
      }
    }
    if (selected.has(value)) selected.delete(value);
    else selected.add(value);
    this.syncChecks();
  }

  private groupKeys(): string[][] {
    return [
      this.items.verdicts.filter(item => item.count > 0).map(item => item.key),
      this.items.priorities.map((item) => item.key),
      this.items.shapes.map((item) => item.key),
      this.items.values.map((item) => item.key),
    ];
  }

  private onDocument = (event: MouseEvent): void => {
    if (this.el.hidden || this.ignoreOutside || this.el.contains(event.target as Node)) {
      return;
    }
    this.hide();
  };

  private syncChecks(): void {
    const selected = this.results ?? this.selected;
    const valueOn = this.results?.size ?? this.matches.filter(item => selected.has(item.key)).length;
    this.el.querySelector(".ho-sheet-filter-count")!.textContent = t("按值 {0} / {1}", valueOn, this.matches.length);
    this.el.querySelector<HTMLButtonElement>('[data-act="ok"]')!.disabled = !valueOn;
    this.el.querySelectorAll<HTMLElement>("[data-value]").forEach(item => {
      const on = (this.body.contains(item) ? selected : this.selected).has(item.dataset.value!);
      item.classList.toggle("is-on", on);
      item.setAttribute("aria-pressed", String(on));
    });
  }
}

function restoreSelection(items: FilterColumnItems, selected: string[] | undefined): Set<string> {
  const all = [
    ...items.verdicts.map((item) => item.key),
    ...items.priorities.map((item) => item.key),
    ...items.shapes.map((item) => item.key),
    ...items.values.map((item) => item.key),
  ];
  if (!selected) {
    return new Set(all);
  }
  const saved = new Set(selected.map(normalizeBadgeFilterValue));
  const next = new Set<string>();
  fillGroup(next, items.verdicts.map((item) => item.key), saved);
  fillGroup(next, items.priorities.map((item) => item.key), saved);
  fillGroup(next, items.shapes.map((item) => item.key), saved);
  if (!items.values.some(item => saved.has(item.key))) {
    for (const item of items.values) next.add(item.key);
  } else {
    for (const item of items.values) {
      if (saved.has(item.key)) next.add(item.key);
    }
  }
  return next;
}

function fillGroup(target: Set<string>, keys: string[], saved: Set<string>): void {
  const chosen = keys.filter((key) => saved.has(key));
  if (chosen.length === 0) {
    for (const key of keys) target.add(key);
    return;
  }
  for (const key of chosen) target.add(key);
}

function listSection(title: string, items: string[]): string {
  if (!items.length) {
    return "";
  }
  return `
    <div class="ho-sheet-filter-group">
      <div class="ho-sheet-filter-group-label">${title}</div>
      <div class="ho-sheet-filter-list">${items.join("")}</div>
    </div>
  `;
}

function listItem(key: string, count: number, on: boolean): string {
  const visual = iconVisual(key);
  return `<button type="button" class="ho-sheet-filter-item${on ? " is-on" : ""}" data-value="${escapeAttr(key)}" title="${escapeAttr(visual.title)} (${count})"><span class="ho-sheet-filter-item-main">${visual.html}<span>${escapeHtml(visual.title)}</span></span><span>(${count})</span></button>`;
}

function iconVisual(key: string): { html: string; title: string } {
  if (key === FILTER_PASS || key === FILTER_FAIL) {
    const verdict = (key === FILTER_PASS ? "pass" : "fail") as CellVerdictMark;
    return {
      title: t(VERDICT_LABELS[verdict]),
      html: markChip(VERDICT_COLORS[verdict], verdictIconSvg(verdict)),
    };
  }
  if (key === FILTER_NONE) {
    return { title: t(FILTER_NONE_LABEL), html: "" };
  }
  if (key === FILTER_PRI_NONE) {
    return { title: t(FILTER_PRI_NONE_LABEL), html: "" };
  }
  if (key === FILTER_SHAPE_NONE) {
    return { title: t(FILTER_SHAPE_NONE_LABEL), html: "" };
  }
  const priority = parsePriorityFilterToken(key);
  if (priority && priority !== "none") {
    return {
      title: t("优先级 {0}", priority),
      html: markChip(PRIORITY_COLORS[priority as CellPriorityMark], String(priority)),
    };
  }
  const shape = parseShapeFilterToken(key);
  if (shape && shape !== "none") {
    return {
      title: t(SHAPE_LABELS[shape]),
      html: markChip(SHAPE_MARK_COLOR, shapeIconSvg(shape)),
    };
  }
  return { title: key, html: "" };
}

function valueItem(item: FilterValueItem, on: boolean): string {
  const chips = [
    ...item.verdicts.filter((flag) => flag === "pass" || flag === "fail").map((flag) => {
      const verdict = flag as CellVerdictMark;
      return markChip(VERDICT_COLORS[verdict], verdictIconSvg(verdict));
    }),
    ...item.priorities.map((n) => markChip(PRIORITY_COLORS[n], String(n))),
    ...item.shapes.map((shape) => markChip(SHAPE_MARK_COLOR, shapeIconSvg(shape))),
  ].join("");
  const label = item.key === "" ? t("空白") : item.key;
  return `<button type="button" class="ho-sheet-filter-item${on ? " is-on" : ""}" aria-pressed="${on}" data-value="${escapeAttr(item.key)}" title="${escapeAttr(label)}"><span class="ho-sheet-filter-item-main"><span>${escapeHtml(label)}</span>${chips}</span><span>(${item.count})</span></button>`;
}

function markChip(color: string, inner: string): string {
  return `<span class="ho-sheet-mark-chip" style="background:${color}">${inner}</span>`;
}

function escapeHtml(text: string): string {
  return text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

function escapeAttr(text: string): string {
  return escapeHtml(text).replace(/"/g, "&quot;");
}
