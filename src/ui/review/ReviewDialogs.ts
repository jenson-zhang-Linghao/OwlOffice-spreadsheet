import { t } from "../../i18n/locale";
import { workbookStatistics } from "../../model/ReviewStatistics";
import type { Workspace } from "../workspace/Workspace";

export function openWorkbookStatistics(workspace: Workspace): void {
  workspace.formulaBarCommit?.();
  workspace.commitEdit("none");
  const { sheet, book } = workbookStatistics(workspace.workbook);
  const dialog = document.createElement("dialog");
  dialog.className = "ho-sheet-page-dialog ho-sheet-review-dialog";
  dialog.setAttribute("aria-label", t("工作簿统计信息"));
  dialog.innerHTML = `
    <form method="dialog">
      <h2>${t("工作簿统计信息")}</h2>
      <div class="ho-sheet-review-stats">
        ${section(t("当前工作表"), [
          [t("最后一个单元格"), sheet.lastCell], [t("包含数据的单元格"), sheet.cells],
          [t("表格"), sheet.tables], [t("公式"), sheet.formulas],
          [t("图表"), sheet.charts], [t("图片"), sheet.images], [t("批注"), sheet.comments], [t("注释"), sheet.notes],
        ])}
        ${section(t("整个工作簿"), [
          [t("工作表"), book.sheets], [t("包含数据的单元格"), book.cells],
          [t("表格"), book.tables], [t("公式"), book.formulas], [t("图表"), book.charts],
        ])}
      </div>
      <footer><button type="submit" autofocus>${t("关闭")}</button></footer>
    </form>
  `;
  showDialog(dialog, workspace.overlayHost);
}

export function protectWorkbookStructure(workspace: Workspace): void {
  const book = workspace.workbook;
  if (workspace.isReadOnly() || workspace.isFillLocked() || book.structurePasswordRequired) return;
  if (book.structureProtected) {
    workspace.setWorkbookStructureProtection(false);
    return;
  }
  workspace.formulaBarCommit?.();
  workspace.commitEdit("none");
  const dialog = document.createElement("dialog");
  dialog.className = "ho-sheet-page-dialog ho-sheet-review-dialog";
  dialog.setAttribute("aria-label", t("保护工作簿"));
  dialog.innerHTML = `
    <form>
      <h2>${t("保护工作簿")}</h2>
      <p>${t("启用结构保护后，无法新增、删除、重命名或移动工作表。工作表内容仍可编辑。")}</p>
      <footer><button type="button" data-cancel>${t("取消")}</button><button type="submit">${t("保护结构")}</button></footer>
    </form>
  `;
  dialog.querySelector("[data-cancel]")!.addEventListener("click", () => dialog.close());
  dialog.querySelector("form")!.addEventListener("submit", (event) => {
    event.preventDefault();
    dialog.close();
    if (workspace.workbook === book) workspace.setWorkbookStructureProtection(true);
  });
  showDialog(dialog, workspace.overlayHost);
}

function section(heading: string, metrics: Array<[string, number | string]>): string {
  return `<section><h3>${heading}</h3><dl>${metrics.map(([label, value]) =>
    `<div><dt>${label}</dt><dd>${typeof value === "number" ? value.toLocaleString("zh-CN") : value}</dd></div>`,
  ).join("")}</dl></section>`;
}

function showDialog(dialog: HTMLDialogElement, host: HTMLElement): void {
  dialog.addEventListener("close", () => dialog.remove(), { once: true });
  host.append(dialog);
  dialog.showModal();
}
