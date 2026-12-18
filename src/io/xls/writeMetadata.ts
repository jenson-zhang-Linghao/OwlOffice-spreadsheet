import type { Workbook } from "../../model/Workbook";
import type { Sheet } from "../../model/Sheet";
import { CellRange } from "../../model/CellRange";
import { validationAreas } from "../../model/WorkbookMetadata";
import { t } from "../../i18n/locale";
import { BiffWriter } from "./BiffWriter";
import { RELATIONS, URL_MONIKER, VALIDATIONS } from "./biffMetadata";
import { writePrintNames } from "./printLayout";
import { writeFormula } from "./writeFormula";

const hyperlinkClass = [0xd0,0xc9,0xea,0x79,0xf9,0xba,0xce,0x11,0x8c,0x82,0,0xaa,0,0x4b,0xa9,0x0b];
const yes = (value?: string) => value === "1" || value === "true";

export function hyperlink(out: BiffWriter, ri: number, ci: number, link: string, tooltip?: string) {
  const range = CellRange.cell(ri, ci);
  out.record(0x01b8, w => {
    w.range(range).bytes(hyperlinkClass).dword(2);
    if (link.startsWith("#")) w.dword(8).dword(link.length).wide(link.slice(1) + "\0");
    else w.dword(3).bytes(URL_MONIKER).dword(2 * (link.length + 1)).wide(link + "\0");
  });
  if (tooltip) out.record(0x0800, w => w.word(0x0800).range(range).wide(tooltip + "\0"));
}

export function validations(out: BiffWriter, book: Workbook, sheet: Sheet) {
  if (!sheet.dataValidations.length) return;
  out.record(0x01b2, w => w.word(0).dword(0).dword(0).dword(0xffffffff).dword(sheet.dataValidations.length));
  for (const rule of sheet.dataValidations) {
    const attrs = rule.attributes;
    const ranges = validationAreas(rule);
    const list = attrs.type === "list";
    const inline = list && rule.formula1?.startsWith('"');
    const kind = VALIDATIONS.indexOf(attrs.type);
    const relation = RELATIONS.indexOf(attrs.operator ?? "between");
    if (!ranges.length || kind < 0 || relation < 0) throw new Error(t("此数据验证规则无法写入 XLS。"));
    const flags = kind | relation << 20 | (attrs.errorStyle === "warning" ? 16 : attrs.errorStyle === "information" ? 32 : 0)
      | (inline ? 0x80 : 0) | (yes(attrs.allowBlank) ? 0x100 : 0) | (yes(attrs.showDropDown) ? 0x200 : 0)
      | (yes(attrs.showInputMessage) ? 0x40000 : 0) | (yes(attrs.showErrorMessage) ? 0x80000 : 0);
    out.record(0x01be, w => {
      w.dword(flags);
      for (const key of ["promptTitle", "errorTitle", "prompt", "error"]) w.string(attrs[key] || "\0");
      for (const [i, formula] of [rule.formula1, rule.formula2].entries()) {
        const code = !formula ? new Uint8Array() : inline && !i
          ? new BiffWriter().byte(0x17).string(formula.slice(1,-1).replaceAll('""','"').replaceAll(",", "\0"), true).data()
          : writeFormula(book, sheet.name, formula, sheet.name + "!" + attrs.sqref, list, [ranges[0].sri, ranges[0].sci]);
        w.word(code.length).word(0).bytes(code);
      }
      w.word(ranges.length);
      for (const range of ranges) w.range(range);
    });
  }
}

export function references(out: BiffWriter, book: Workbook) {
  const count = book.sheets.length;
  out.record(0x01ae, w => w.word(count).word(0x0401));
  out.record(0x0017, w => {
    w.word(count);
    for (let i = 0; i < count; i++) w.word(0).word(i).word(i);
  });
  for (const { name, formula, scope, hidden } of book.definedNames) {
    const index = scope ? book.sheets.findIndex(s => s.name === scope) + 1 : 0;
    if (scope && !index || name.length > 255) throw new Error(t("命名范围 {0} 无法写入 XLS。", name));
    const tokens = writeFormula(book, scope, formula, name, true);
    out.record(0x0018, w => w.word(Number(yes(hidden))).byte(0).byte(name.length).word(tokens.length)
      .word(0).word(index).dword(0).byte(1).wide(name).bytes(tokens));
  }
  // Append reserved names after user names to keep PtgName indices stable.
  book.sheets.forEach((sheet, index) => writePrintNames(out, sheet, index));
}
