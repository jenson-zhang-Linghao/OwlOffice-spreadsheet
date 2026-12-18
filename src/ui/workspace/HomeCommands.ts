import { openRuleManager } from "../data/RuleManager";
import { t } from "../../i18n/locale";
import { ResizeCommand, captureDimensionSizes } from "../../edit/ResizeCommand";
import { ReplaceCellsCommand, type CellReplacement } from "../../edit/ReplaceCellsCommand";
import { copyMovedCell, sortedCellChanges } from "../../edit/sortCells";
import { formulaStub, guessNumberRange } from "../../formula/FormulaInsert";
import { scanFormulaRefs } from "../../formula/formulaRefs";
import type { AutoFilterJson } from "../../model/AutoFilter";
import { cellDisplay, cloneCell, isFormula, type Cell } from "../../model/Cell";
import { CellRange } from "../../model/CellRange";
import { CELL_STYLE_PRESETS, DEFAULT_COLOR_SCALE, TABLE_STYLE_PRESETS, clearRulesInRanges, parseHomeRange, type ConditionalRule, type StyledTable } from "../../model/HomeStyles";
import { cellIsFormula } from "../../model/InputParse";
import { isTextFormat } from "../../model/NumberFormat";
import type { Sheet } from "../../model/Sheet";
import { currentRegion, hasValue } from "../../model/SheetRegion";
import { cellLineHeight, measurerForStyle, wrapLines } from "../../render/textLayout";
import { CELL_PAD, MIN_COL_WIDTH, MIN_ROW_HEIGHT } from "../../shared/constants";
import { copyText, pasteText } from "../input/systemClipboard";
import { FONT_SIZES } from "../ribbon/HomeRibbon";
import type { PasteMode, Workspace } from "./Workspace";

type FillDirection = "down" | "up" | "right" | "left";

export class HomeCommands {
  constructor(private readonly workspace: Workspace) {}

  run(command: string): void {
    const ws = this.workspace;
    ws.commitEdit("none");

    if (command.startsWith("condition-")) {
      this.condition(command.slice("condition-".length));
      return;
    }
    if (command.startsWith("style-")) {
      const preset = CELL_STYLE_PRESETS.find((item) => item.id === command.slice(6));
      if (preset) ws.applyCellStyle(preset.id === "normal" ? "clear" : preset.style);
      return;
    }
    if (command.startsWith("table-")) {
      this.table(command.slice(6));
      return;
    }
    if (command.startsWith("autosum-")) {
      this.autoSum(command.slice(8));
      return;
    }
    if (command.startsWith("rotate-")) {
      const value = command.slice(7);
      ws.applyFormat({ type: "rotation", value: value === "vertical" ? value : Number(value) });
      return;
    }

    switch (command) {
      case "copy": void copyText(ws.copy()); break;
      case "cut": void copyText(ws.cut()); break;
      case "paste": void this.paste("all"); break;
      case "paste-text": void this.pasteFromSystem(true); break;
      case "paste-values": void this.paste("values"); break;
      case "paste-formulas": void this.paste("formulas"); break;
      case "paste-format": void this.paste("format"); break;
      case "paste-transpose": void this.paste("transpose"); break;
      case "font-grow": this.changeFontSize(true); break;
      case "font-shrink": this.changeFontSize(false); break;
      case "underline-single": ws.applyFormat({ type: "setUnderline", value: true }); break;
      case "underline-double": ws.applyFormat({ type: "setUnderline", value: "double" }); break;
      case "underline-none": ws.applyFormat({ type: "setUnderline", value: false }); break;
      case "indent-more": ws.applyFormat({ type: "indent", value: 1 }); break;
      case "indent-less": ws.applyFormat({ type: "indent", value: -1 }); break;
      case "merge-center": ws.mergeSelection("center"); break;
      case "merge-across": ws.mergeSelection("across"); break;
      case "insert-row": ws.insertRow(); break;
      case "insert-column": ws.insertColumn(); break;
      case "insert-sheet": this.addSheet(); break;
      case "delete-row": ws.deleteRow(); break;
      case "delete-column": ws.deleteColumn(); break;
      case "delete-sheet": this.deleteSheet(); break;
      case "rename-sheet": ws.requestRenameActiveSheet(); break;
      case "row-height": this.resize("row"); break;
      case "autofit-row": this.resize("row", true); break;
      case "column-width": this.resize("column"); break;
      case "autofit-column": this.resize("column", true); break;
      case "fill-down": this.fill("down"); break;
      case "fill-up": this.fill("up"); break;
      case "fill-right": this.fill("right"); break;
      case "fill-left": this.fill("left"); break;
      case "fill-series": this.fillSeries(); break;
      case "clear-contents": ws.clearSelection(); break;
      case "clear-notes": ws.clearSelection("notes"); break;
      case "clear-formats": ws.clearSelection("formats"); break;
      case "clear-all": ws.clearSelection("all"); break;
      case "sort-asc": this.sort("asc"); break;
      case "sort-desc": this.sort("desc"); break;
      case "filter-clear": this.clearFilter(); break;
      case "filter-value": this.filterActiveColumn(false); break;
      case "filter-clear-column": this.filterActiveColumn(true); break;
      case "filter-reapply": ws.sheet().refreshFilterView(); ws.afterChange(); break;
      case "go-to": this.goTo(); break;
      case "select-formulas": this.select("formulas"); break;
      case "select-constants": this.select("constants"); break;
      case "select-blanks": this.select("blanks"); break;
      case "add-ins": this.openAddIns(); break;
    }
  }

  private changeFontSize(increase: boolean): void {
    const ws = this.workspace;
    const current = ws.formatState().fontSizePt;
    const size = increase
      ? FONT_SIZES.find((value) => value > current)
      : [...FONT_SIZES].reverse().find((value) => value < current);
    if (size !== undefined) ws.applyFormat({ type: "fontSizePt", value: size });
  }

  private async paste(mode: PasteMode): Promise<void> {
    const ws = this.workspace;
    if (mode !== "all" && ws.clipboard.payload) {
      ws.pasteInternal(mode);
    } else if (mode === "all" || mode === "values") {
      await this.pasteFromSystem(false);
    }
  }

  private async pasteFromSystem(textOnly: boolean): Promise<void> {
    const ws = this.workspace;
    const sheet = ws.sheet();
    const { ri, ci } = ws.selection;
    const text = await pasteText();
    if (ws.sheet() !== sheet || ws.selection.ri !== ri || ws.selection.ci !== ci) return;
    if (!textOnly && ws.clipboard.payload && (!text || text === ws.clipboard.toTsv())) ws.pasteInternal();
    else if (text) ws.pasteTsv(text);
    else if (textOnly && ws.clipboard.payload) ws.pasteTsv(ws.clipboard.toTsv());
    else window.alert(t("未读取到可粘贴的内容。可使用系统粘贴快捷键重试。"));
  }

  private fill(direction: FillDirection): void {
    const ws = this.workspace;
    const sheet = ws.sheet();
    const range = ws.selection.range.clone();
    if (ws.selection.ranges().length !== 1) return window.alert(t("请选择一个连续区域。"));
    // A single row or column takes its source from the adjacent edge.
    if (direction === "down") {
      if (range.rowCount() === 1) {
        do { range.sri--; } while (sheet.autoFilter.hiddenRows.has(range.sri));
      } else {
        while (range.sri <= range.eri && sheet.autoFilter.hiddenRows.has(range.sri)) range.sri++;
      }
    } else if (direction === "up") {
      if (range.rowCount() === 1) {
        do { range.eri++; } while (sheet.autoFilter.hiddenRows.has(range.eri));
      } else {
        while (range.eri >= range.sri && sheet.autoFilter.hiddenRows.has(range.eri)) range.eri--;
      }
    }
    if (range.sri > range.eri) return;
    if (range.colCount() === 1 && direction === "right") range.sci--;
    if (range.colCount() === 1 && direction === "left") range.eci++;
    if (range.sri < 0 || range.sci < 0 || range.eri >= sheet.rows.len || range.eci >= sheet.cols.len) return;
    if (!this.canEdit(range)) return;
    if (sheet.merges.intersects(range)) return window.alert(t("请先取消所选区域中的合并单元格。"));
    const changes: CellReplacement[] = [];
    range.each((ri, ci) => {
      if (sheet.autoFilter.hiddenRows.has(ri)) return;
      const srcRi = direction === "down" ? range.sri : direction === "up" ? range.eri : ri;
      const srcCi = direction === "right" ? range.sci : direction === "left" ? range.eci : ci;
      if (srcRi === ri && srcCi === ci) return;
      const cell = copyMovedCell(sheet, srcRi, srcCi, ri, ci) ?? {};
      cell.comment = sheet.getCell(ri, ci)?.comment;
      if (cell.comment) delete cell.note;
      changes.push({ ri, ci, cell });
    });
    if (sheet.dataValidations.length && !ws.acceptsInput(changes.map(({ ri, ci, cell }) =>
      ({ ri, ci, text: cell?.text ?? "", value: cell?.value })))) return;
    this.replace(changes);
  }

  private fillSeries(): void {
    const ws = this.workspace;
    const range = ws.selection.range;
    if (!range.multiple() || ws.sheet().merges.intersects(range)) return;
    const axis = range.rowCount() > 1 ? "vertical" : "horizontal";
    const source = axis === "vertical"
      ? new CellRange(range.sri, range.sci, range.sri, range.eci)
      : new CellRange(range.sri, range.sci, range.eri, range.sci);
    ws.applyFill(source, range, axis);
  }

  private autoSum(name: string): void {
    const ws = this.workspace;
    ws.formulaBarCommit?.();
    ws.commitEdit("none");
    const sheet = ws.sheet();
    const range = ws.selection.range;
    if (!range.multiple()) {
      const guess = guessNumberRange(sheet, range.sri, range.sci);
      if (!guess) {
        ws.insertFunction(name);
        return;
      }
      if (!ws.canEditCell()) return;
      ws.rememberFunction(name);
      const formula = formulaStub(name, guess);
      const start = formula.indexOf("(") + 1;
      ws.enterEdit(formula);
      ws.editor.setSelectionRange(start, start + guess.length);
      ws.updateFormulaEdit(formula, start);
      return;
    }
    if (sheet.merges.intersects(range)) return;
    const horizontal = range.rowCount() === 1;
    const changes: CellReplacement[] = [];
    const endEmpty = horizontal
      ? !hasValue(sheet.getCell(range.sri, range.eci))
      : Array.from({ length: range.colCount() }, (_, offset) => range.sci + offset)
        .every((ci) => !hasValue(sheet.getCell(range.eri, ci)));
    for (let index = horizontal ? range.sri : range.sci; index <= (horizontal ? range.eri : range.eci); index += 1) {
      const ri = horizontal ? index : range.eri + Number(!endEmpty);
      const ci = horizontal ? range.eci + Number(!endEmpty) : index;
      if (!ws.canEditCell(ri, ci)) {
        ws.onLockedEdit?.();
        return;
      }
      if (hasValue(sheet.getCell(ri, ci)) || sheet.merges.getFirstIncludes(ri, ci)) {
        window.alert(t("请为结果留出空白单元格。"));
        return;
      }
      const source = horizontal
        ? new CellRange(ri, range.sci, ri, ci - 1)
        : new CellRange(range.sri, ci, ri - 1, ci);
      changes.push({ ri, ci, cell: sumCell(sheet, ri, ci, name, source.toString()) });
    }
    const first = changes[0];
    const last = changes[changes.length - 1];
    ws.rememberFunction(name);
    ws.selection.setRange(first.ri, first.ci, last.ri, last.ci, sheet);
    this.replace(changes);
    ws.ensureVisible();
  }

  private condition(kind: string): void {
    const ws = this.workspace;
    if (ws.sheet().protected || !ws.canEditSelection()) {
      ws.onLockedEdit?.();
      return;
    }
    const sheet = ws.sheet();
    const ranges = ws.selection.ranges();
    const previous = sheet.conditionalRules;
    let next: ConditionalRule[];
    if (kind === "manage" || kind === "new") {
      if (!ws.canMutateStructure()) return ws.onLockedEdit?.();
      return openRuleManager(ws, kind === "new");
    }
    if (kind === "clear-all") {
      if (!ws.canMutateStructure()) return;
      next = [];
    } else if (kind === "clear-selection") {
      next = clearRulesInRanges(previous, ranges);
    } else if (kind === "color-scale") {
      next = [...ranges.map((range): ConditionalRule => ({
        kind: "colorScale", ref: range.toString(), stops: DEFAULT_COLOR_SCALE,
      })), ...previous];
    } else {
      let first: number | string | undefined;
      let second: number | undefined;
      if (kind === "text") {
        first = window.prompt(t("突出显示包含以下文本的单元格"))?.trim();
        if (!first) return;
      } else if (kind !== "duplicate") {
        first = askNumber(kind === "between" ? t("输入下限") : t("输入条件数值"), "0");
        if (first === undefined) return;
        if (kind === "between") {
          second = askNumber(t("输入上限"), String(first));
          if (second === undefined) return;
          if (first > second) [first, second] = [second, first];
        }
      }
      next = [...ranges.map((range) => ({ kind: kind as ConditionalRule["kind"], ref: range.toString(), first, second })), ...previous];
    }
    if (next.length || previous.length) {
      this.change(() => { sheet.conditionalRules = next; }, () => { sheet.conditionalRules = previous; });
    }
  }

  private table(styleId: string): void {
    const ws = this.workspace;
    const sheet = ws.sheet();
    const selected = ws.selection.range;
    const target = selected.multiple() ? selected : currentRegion(sheet, selected);
    const style = TABLE_STYLE_PRESETS.find((item) => item.id === styleId);
    if (!style || !this.canEdit(target)) return;
    if (!ws.canMutateStructure()) {
      ws.onLockedEdit?.();
      return;
    }
    if (!target.multiple() || sheet.merges.intersects(target)) {
      window.alert(t("请选择至少两个未合并的单元格。"));
      return;
    }
    const previous = sheet.styledTables;
    const existing = previous.find((table) => CellRange.valueOf(table.ref).intersects(target));
    if (existing && !CellRange.valueOf(existing.ref).equals(target)) {
      window.alert(t("选区与现有表格重叠，请选择整张表格后修改样式。"));
      return;
    }
    const headers = new Set<string>();
    for (let ci = target.sci; ci <= target.eci; ci += 1) {
      const cell = sheet.getCell(target.sri, ci);
      const text = cell?.text?.trim().toLowerCase();
      if (typeof cell?.value !== "number" && !isFormula(cell?.text) && text) headers.add(text);
    }
    const header = existing?.header ?? (headers.size === target.colCount());
    const table: StyledTable = {
      ref: target.toString(),
      name: existing?.name ?? this.nextTableName(),
      theme: style.theme,
      header,
      striped: true,
    };
    const beforeFilter = sheet.captureFilter();
    const nextFilter: AutoFilterJson = header && !beforeFilter.ref ? { ref: table.ref } : beforeFilter;
    this.change(
      () => { sheet.styledTables = [...previous.filter((item) => item !== existing), table]; sheet.restoreFilter(nextFilter); },
      () => { sheet.styledTables = previous; sheet.restoreFilter(beforeFilter); },
    );
  }

  private nextTableName(): string {
    const taken = new Set(this.workspace.workbook.sheets.flatMap((sheet) => sheet.styledTables.map((table) => table.name.toLowerCase())));
    let number = 1;
    while (taken.has(`table${number}`)) number += 1;
    return `Table${number}`;
  }

  private resize(axis: "row" | "column", automatic = false): void {
    const ws = this.workspace;
    if (!ws.canMutateStructure()) {
      ws.onLockedEdit?.();
      return;
    }
    const sheet = ws.sheet();
    const rowAxis = axis === "row";
    const indexes = ws.selection.dimensionIndexes(axis);
    const currentSize = (index: number) => rowAxis ? sheet.rows.getHeight(index) : sheet.cols.getWidth(index);
    const initial = currentSize(indexes.values().next().value ?? 0);
    const size = automatic ? undefined : askNumber(rowAxis ? t("输入行高（像素）") : t("输入列宽（像素）"), String(initial));
    if (!automatic && (size === undefined || size <= 0)) return;
    const before = captureDimensionSizes(sheet, axis, indexes);
    const auto = automatic ? fitSizes(sheet, axis, indexes) : new Map<number, number>();
    const minimum = rowAxis ? MIN_ROW_HEIGHT : MIN_COL_WIDTH;
    const fallback = rowAxis ? sheet.rows.height : sheet.cols.width;
    const after = new Map(Array.from(indexes, (index) => [
      index, Math.max(minimum, Math.min(2000, Math.round(size ?? auto.get(index) ?? fallback))),
    ]));
    ws.history.do(new ResizeCommand(ws, axis, before, after));
  }

  private sort(order: "asc" | "desc"): void {
    const ws = this.workspace;
    const sheet = ws.sheet();
    const selected = ws.selection.range;
    const filter = sheet.autoFilter;
    const filterBounds = filter.active() && filter.range().contains(selected) ? filter.range() : undefined;
    const table = sheet.styledTables.find((item) => CellRange.valueOf(item.ref).contains(selected));
    const tableBounds = table ? CellRange.valueOf(table.ref) : undefined;
    const range = filterBounds ?? (selected.multiple() ? selected.clone() : (tableBounds ?? currentRegion(sheet, selected)));
    if (filterBounds || (table?.header && range.sri === tableBounds?.sri)) range.sri += 1;
    if (range.rowCount() < 2 || !this.canEdit(range)) return;
    if (sheet.merges.intersects(range)) {
      window.alert(t("排序区域含合并单元格，请先取消合并。"));
      return;
    }
    const changes = sortedCellChanges(sheet, range, ws.selection.ci, order);
    if (filterBounds && filter.sort) {
      const before = sheet.captureFilter();
      const after = { ...before, sort: null };
      const replace = new ReplaceCellsCommand(ws, changes);
      ws.history.do({
        do: () => { sheet.restoreFilter(after); replace.do(); },
        undo: () => { sheet.restoreFilter(before); replace.undo(); },
      });
    } else {
      this.replace(changes);
    }
  }

  private filterActiveColumn(clear: boolean): void {
    const ws = this.workspace;
    if (!ws.canMutateStructure()) return;
    const sheet = ws.sheet();
    const { ri, ci } = ws.selection;
    const filter = sheet.autoFilter;
    const range = filter.range();
    if (!filter.active() || !range.includes(ri, ci) || (!clear && ri === range.sri)) return;
    const before = sheet.captureFilter();
    const filters = (before.filters ?? []).filter((item) => item.ci !== ci);
    if (!clear) {
      const value = cellDisplay(sheet.getCell(ri, ci), sheet.getCellStyle(ri, ci));
      filters.push({ ci, operator: "value-in", value: [value] });
    }
    const after = { ...before, filters };
    this.change(() => sheet.restoreFilter(after), () => sheet.restoreFilter(before));
  }

  private clearFilter(): void {
    const sheet = this.workspace.sheet();
    const before = sheet.captureFilter();
    if (!before.ref) return;
    this.change(() => sheet.restoreFilter({ ref: before.ref }), () => sheet.restoreFilter(before));
  }

  private goTo(): void {
    const ws = this.workspace;
    const ref = window.prompt(t("输入单元格或区域地址"), ws.selection.range.toString());
    if (ref === null) return;
    const range = parseHomeRange(ref.trim());
    const sheet = ws.sheet();
    if (!range || range.eri >= sheet.rows.len || range.eci >= sheet.cols.len) {
      window.alert(t("地址超出当前工作表范围。"));
      return;
    }
    ws.revealCell(ws.workbook.activeIndex, range.sri, range.sci);
    ws.selection.setRange(range.sri, range.sci, range.eri, range.eci, sheet);
    ws.render();
    ws.emitUi();
    ws.focusGrid();
  }

  private select(kind: "formulas" | "constants" | "blanks"): void {
    const ws = this.workspace;
    const sheet = ws.sheet();
    const selections = ws.selection.ranges();
    const bounds = selections.length === 1 && !selections[0].multiple()
      ? [sheet.usedRange() ?? selections[0]]
      : selections;
    const found = new Map<string, CellRange>();
    for (const range of bounds) {
      range.each((ri, ci) => {
        const origin = sheet.mergeOrigin(ri, ci);
        const cell = sheet.getCell(origin.ri, origin.ci);
        const formula = cellIsFormula(cell, sheet.getCellStyle(origin.ri, origin.ci));
        const match = kind === "formulas" ? formula : kind === "constants" ? !formula && hasValue(cell) : !hasValue(cell);
        if (match) {
          const box = sheet.merges.getFirstIncludes(ri, ci) ?? CellRange.cell(ri, ci);
          found.set(box.toString(), box);
        }
      });
    }
    const ranges = [...found.values()];
    if (!ranges.length) {
      window.alert(t("没有找到匹配的单元格。"));
      return;
    }
    const [first, ...others] = ranges;
    ws.revealCell(ws.workbook.activeIndex, first.sri, first.sci);
    ws.selection.extras = others;
    ws.render();
    ws.emitUi();
  }

  private openAddIns(): void {
    const dialog = document.createElement("dialog");
    dialog.className = "ho-home-add-ins";
    dialog.setAttribute("aria-label", t("内置加载项"));
    dialog.innerHTML = `<h2>${t("内置加载项")}</h2><form method="dialog">
      <button value="trim">${t("清理选区文本空格")}</button>
      <button value="references">${t("查看当前公式的引用")}</button>
      <button value="close">${t("关闭")}</button>
    </form>`;
    this.workspace.overlayHost.append(dialog);
    dialog.addEventListener("close", () => {
      dialog.remove();
      if (dialog.returnValue === "trim") this.trimText();
      if (dialog.returnValue === "references") this.showReferences();
      this.workspace.focusGrid();
    }, { once: true });
    dialog.showModal();
  }

  private trimText(): void {
    const ws = this.workspace;
    if (!ws.canEditSelection()) {
      ws.onLockedEdit?.();
      return;
    }
    const changes = new Map<string, CellReplacement>();
    for (const range of ws.selection.ranges()) {
      range.each((ri, ci) => {
        const cell = ws.sheet().getCell(ri, ci);
        if (!cell?.text || typeof cell.value === "number" || cellIsFormula(cell, ws.sheet().getCellStyle(ri, ci))) return;
        const text = cell.text.trim().replace(/[ \t]+/g, " ");
        if (text !== cell.text) changes.set(`${ri},${ci}`, { ri, ci, cell: { ...cell, text, value: undefined } });
      });
    }
    this.replace([...changes.values()]);
  }

  private showReferences(): void {
    const ws = this.workspace;
    const cell = ws.sheet().getCell(ws.selection.ri, ws.selection.ci);
    const refs = cellIsFormula(cell, ws.sheet().getCellStyle(ws.selection.ri, ws.selection.ci))
      ? scanFormulaRefs(cell?.text ?? "", ws.sheet().name)
      : [];
    window.alert(refs.length ? [...new Set(refs.map((item) => item.raw))].join("\n") : t("当前单元格没有公式引用。"));
  }

  private addSheet(): void {
    const ws = this.workspace;
    if (!ws.canChangeSheetTabs()) {
      ws.onLockedEdit?.();
      return;
    }
    const workbook = ws.workbook;
    const active = workbook.activeIndex;
    let added: Sheet | undefined;
    this.change(() => {
      if (!added) {
        added = workbook.addSheet();
      } else {
        workbook.sheets.push(added);
        workbook.setActive(workbook.sheets.length - 1);
      }
      ws.selection.set(0, 0);
    }, () => {
      const index = added ? workbook.sheets.indexOf(added) : -1;
      if (index >= 0) workbook.deleteSheet(index);
      workbook.setActive(active);
      ws.selection.set(0, 0);
    }, () => ws.canChangeSheetTabs());
  }

  private deleteSheet(): void {
    const ws = this.workspace;
    if (!ws.canChangeSheetTabs()) {
      ws.onLockedEdit?.();
      return;
    }
    const workbook = ws.workbook;
    if (workbook.visibleSheetIndices().length <= 1 || !window.confirm(t("删除工作表“{0}”？", ws.sheet().name))) return;
    const index = workbook.activeIndex;
    const sheet = ws.sheet();
    this.change(() => {
      workbook.deleteSheet(workbook.sheets.indexOf(sheet));
      ws.selection.set(0, 0);
      ws.engine().recalculate(ws.sheet());
    }, () => {
      workbook.sheets.splice(index, 0, sheet);
      workbook.setActive(index);
      ws.selection.set(0, 0);
      ws.engine().recalculate(ws.sheet());
    }, () => ws.canChangeSheetTabs());
  }

  private canEdit(range: CellRange): boolean {
    if (!this.workspace.sheet().protected && this.workspace.canEditRange(range)) return true;
    this.workspace.onLockedEdit?.();
    return false;
  }

  private change(apply: () => void, revert: () => void, canReplay?: () => boolean): void {
    const ws = this.workspace;
    ws.history.do({
      do: () => { apply(); ws.afterChange(); },
      undo: () => { revert(); ws.afterChange(); },
      canReplay,
    });
  }

  private replace(changes: CellReplacement[]): void {
    if (changes.length) this.workspace.history.do(new ReplaceCellsCommand(this.workspace, changes));
  }
}

function askNumber(title: string, initial: string): number | undefined {
  const answer = window.prompt(title, initial);
  if (answer === null) return undefined;
  if (!answer.trim() || !Number.isFinite(Number(answer))) {
    window.alert(t("请输入有效数字。"));
    return undefined;
  }
  return Number(answer);
}

function sumCell(sheet: Sheet, ri: number, ci: number, fn: string, ref: string): Cell {
  const cell = cloneCell(sheet.getCell(ri, ci)) ?? {};
  const style = sheet.rawStyle(ri, ci);
  if (isTextFormat(style.numFmt)) cell.style = sheet.addStyle({ ...style, numFmt: "General" });
  cell.text = formulaStub(fn, ref);
  delete cell.value;
  return cell;
}

function fitSizes(sheet: Sheet, axis: "row" | "column", indexes: Set<number>): Map<number, number> {
  const sizes = new Map<number, number>();
  sheet.rows.each((ri, row) => {
    if (axis === "row" && !indexes.has(ri)) return;
    for (const [key, cell] of Object.entries(row.cells ?? {})) {
      const ci = Number(key);
      if (axis === "column" && !indexes.has(ci)) continue;
      if (sheet.merges.getFirstIncludes(ri, ci)) continue;
      const style = sheet.getCellStyle(ri, ci);
      const text = cellDisplay(cell, style);
      if (!text) continue;
      const index = axis === "row" ? ri : ci;
      const measure = measurerForStyle(style);
      const pad = CELL_PAD + (style.indent ?? 0) * 9;
      const lines = wrapLines(measure, text, Math.max(1, sheet.cols.getWidth(ci) - pad * 2), axis === "row" && !!style.textwrap);
      const width = Math.max(...lines.map((line) => measure.measureText(line)));
      const height = cellLineHeight(style) * lines.length;
      const angle = typeof style.rotation === "number" ? Math.abs(style.rotation) * Math.PI / 180 : 0;
      const length = axis === "row"
        ? style.rotation === "vertical" ? Array.from(text).length * cellLineHeight(style) : height * Math.cos(angle) + width * Math.sin(angle)
        : style.rotation === "vertical" ? cellLineHeight(style) : width * Math.cos(angle) + height * Math.sin(angle);
      sizes.set(index, Math.max(sizes.get(index) ?? 0, Math.ceil(length + (axis === "row" ? CELL_PAD : pad) * 2)));
    }
  });
  return sizes;
}
