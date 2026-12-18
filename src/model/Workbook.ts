import { t } from "../i18n/locale";
import type { FileSharing, WorkbookProtection } from "./WorkbookProtection";
import { Sheet, type SheetVisibility } from "./Sheet";
import { shiftSheetFormulas } from "../formula/shiftRefs";
import { renameFormulaSheet } from "../formula/formulaRefs";
import { cellIsFormula } from "./InputParse";
import { mapChartReferences } from "./SheetChart";
import type { DefinedName } from "./WorkbookMetadata";

const INVALID_SHEET_CHARS = /[:\\/?*[\]]/;
const CHECKMARKS_NAME = "__xld_checkmarks";
const EDITABLES_NAME = "__so_editables";
const CELL_MARKS_NAME = "__so_cell_marks";

export function validateSheetName(name: string, sheets: Sheet[], index: number): string | undefined {
  const next = name.trim();
  if (!next) {
    return t("工作表名称不能为空");
  }
  if (next.length > 31) {
    return t("工作表名称不能超过 31 个字符");
  }
  if (INVALID_SHEET_CHARS.test(next)) {
    return t("工作表名称不能包含 : \\ / ? * [ ]");
  }
  if (next.startsWith("'") || next.endsWith("'")) {
    return t("工作表名称不能以引号开头或结尾");
  }
  if (next === CHECKMARKS_NAME || next === EDITABLES_NAME || next === CELL_MARKS_NAME) {
    return t("该名称不可用");
  }
  const taken = sheets.some((sheet, i) => (
    i !== index && sheet.name.trim().toLowerCase() === next.toLowerCase()
  ));
  if (taken) {
    return t("已存在同名工作表");
  }
  return undefined;
}

export class Workbook {
  sheets: Sheet[] = [];
  activeIndex = 0;
  protection: WorkbookProtection = {};
  fileSharing: FileSharing = {};
  definedNames: DefinedName[] = [];
  importWarnings: string[] = [];
  /** Original OLE bytes, used only by the native XLS save path. */
  xlsSource?: ArrayBuffer;
  xlsSkippedIds: number[] = [];

  resolveName(name: string, sheet: Sheet, explicitScope?: string): DefinedName | undefined {
    const target = name.toUpperCase();
    const scope = (explicitScope ?? sheet.name).toUpperCase();
    const local = this.definedNames.find((entry) => entry.scope?.toUpperCase() === scope && entry.name.toUpperCase() === target);
    return local ?? (explicitScope ? undefined : this.definedNames.find((entry) => !entry.scope && entry.name.toUpperCase() === target));
  }

  get structureProtected(): boolean {
    return this.protection.lockStructure === "1" || this.protection.lockStructure === "true";
  }

  get readOnlyRecommended(): boolean {
    return this.fileSharing.readOnlyRecommended === "1" || this.fileSharing.readOnlyRecommended === "true";
  }

  get writeReserved(): boolean {
    const password = this.fileSharing.reservationPassword;
    return !!(this.fileSharing.hashValue || (password && !/^0+$/.test(password)));
  }

  visibleSheetIndices(): number[] {
    return this.sheets.flatMap((sheet, index) => sheet.visibility === "visible" ? [index] : []);
  }

  ensureVisibleActiveSheet(): void {
    if (this.sheets[this.activeIndex]?.visibility === "visible") return;
    const visible = this.visibleSheetIndices();
    this.activeIndex = visible.find((index) => index >= this.activeIndex) ?? visible.at(-1) ?? 0;
    if (!visible.length && this.sheets.length) this.sheets[0].visibility = "visible";
  }

  setSheetVisibility(index: number, visibility: SheetVisibility): boolean {
    const sheet = this.sheets[index];
    if (!sheet || sheet.visibility === visibility) return false;
    if (visibility !== "visible" && sheet.visibility === "visible" && this.visibleSheetIndices().length <= 1) return false;
    sheet.visibility = visibility;
    this.ensureVisibleActiveSheet();
    return true;
  }

  get structurePasswordRequired(): boolean {
    return !!(this.protection.workbookPassword || this.protection.workbookHashValue);
  }

  setStructureProtection(enabled: boolean): boolean {
    if (this.structurePasswordRequired || enabled === this.structureProtected) return false;
    if (enabled) this.protection.lockStructure = "1";
    else delete this.protection.lockStructure;
    return true;
  }

  /** 模版开启「编辑控制」后，使用该模版的表格会锁定未标记格。 */
  keepEditables = false;
  /** 文件里写过编辑控制隐藏页（含 enabled=off）。用来区分「从未配置」和「明确关闭」。 */
  editControlConfigured = false;
  /** 普通表填充态：未标记的单元格不可编辑。 */
  enforceEditLock = false;

  static blank(name = "Sheet1"): Workbook {
    const book = new Workbook();
    book.sheets.push(new Sheet(name));
    return book;
  }

  active(): Sheet {
    return this.sheets[this.activeIndex] ?? this.sheets[0];
  }

  sheetNamed(name: string): Sheet | undefined {
    return this.sheets.find((sheet) => sheet.name.toLowerCase() === name.toLowerCase());
  }

  addSheet(name?: string): Sheet {
    const sheet = new Sheet(name ?? this.uniqueSheetName());
    this.sheets.push(sheet);
    this.activeIndex = this.sheets.length - 1;
    return sheet;
  }

  deleteSheet(index: number): void {
    if (this.sheets.length <= 1 || !Number.isInteger(index) || !this.sheets[index]) {
      return;
    }
    if (this.sheets[index].visibility === "visible" && this.visibleSheetIndices().length <= 1) return;
    const [deleted] = this.sheets.splice(index, 1);
    this.definedNames = this.definedNames.filter(({ scope }) => scope !== deleted.name);
    shiftSheetFormulas(deleted, undefined, this);
    for (const owner of this.sheets) {
      owner.charts = owner.charts.map((chart) => mapChartReferences(chart, (ref) =>
        ref.sheet?.toLowerCase() === deleted.name.toLowerCase() ? { ref: "" } : ref));
    }
    if (index < this.activeIndex) this.activeIndex -= 1;
    this.activeIndex = Math.min(this.activeIndex, this.sheets.length - 1);
    this.ensureVisibleActiveSheet();
  }

  moveSheet(from: number, to: number): boolean {
    const count = this.sheets.length;
    if (count < 2 || from === to) {
      return false;
    }
    if (!Number.isInteger(from) || !Number.isInteger(to)) {
      return false;
    }
    if (from < 0 || to < 0 || from >= count || to >= count) {
      return false;
    }
    const [sheet] = this.sheets.splice(from, 1);
    if (!sheet) {
      return false;
    }
    this.sheets.splice(to, 0, sheet);
    if (this.activeIndex === from) {
      this.activeIndex = to;
    } else if (from < this.activeIndex && to >= this.activeIndex) {
      this.activeIndex -= 1;
    } else if (from > this.activeIndex && to <= this.activeIndex) {
      this.activeIndex += 1;
    }
    return true;
  }

  renameSheet(index: number, name: string): boolean {
    const sheet = this.sheets[index];
    const next = name.trim();
    if (!sheet || validateSheetName(next, this.sheets, index)) {
      return false;
    }
    const previous = sheet.name;
    if (previous === next) return true;
    sheet.name = next;
    for (const entry of this.definedNames) {
      if (entry.scope === previous) entry.scope = next;
      entry.formula = renameFormulaSheet(entry.formula.startsWith("=") ? entry.formula : `=${entry.formula}`, previous, next).slice(1);
    }
    for (const entry of this.sheets) {
      entry.dataValidations = entry.dataValidations.map((rule) => ({
        ...rule, formula1: rule.formula1 && renameFormulaSheet(rule.formula1, previous, next),
        formula2: rule.formula2 && renameFormulaSheet(rule.formula2, previous, next),
      }));
      entry.conditionalRules = entry.conditionalRules.map((rule) => rule.kind === "expression" && typeof rule.first === "string"
        ? { ...rule, first: renameFormulaSheet(rule.first, previous, next) } : rule);
      entry.charts = entry.charts.map((chart) => mapChartReferences(chart, (ref) =>
        ref.sheet?.toLowerCase() === previous.toLowerCase() ? { ...ref, sheet: next } : ref));
      entry.rows.each((ri, row) => {
        for (const [column, cell] of Object.entries(row.cells ?? {})) {
          if (cell.hyperlink?.startsWith("#")) {
            cell.hyperlink = "#" + renameFormulaSheet("=" + cell.hyperlink.slice(1), previous, next).slice(1);
          }
          if (cell.text?.startsWith("=") && cellIsFormula(cell, entry.rawStyle(ri, Number(column)))) {
            const renamed = renameFormulaSheet(cell.text, previous, next);
            if (cell.cachedFormula === cell.text) cell.cachedFormula = renamed;
            cell.text = renamed;
          }
        }
      });
    }
    return true;
  }

  uniqueSheetName(prefix = "Sheet"): string {
    let n = this.sheets.length + 1;
    let name = `${prefix}${n}`;
    while (this.sheets.some((sheet) => sheet.name.trim().toLowerCase() === name.toLowerCase())) {
      n += 1;
      name = `${prefix}${n}`;
    }
    return name;
  }

  setActive(index: number): void {
    if (this.sheets[index]?.visibility === "visible") {
      this.activeIndex = index;
    }
  }
}
