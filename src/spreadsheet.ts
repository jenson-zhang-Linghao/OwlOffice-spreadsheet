import { getLocale, mountLocalized, refreshLocalizedUI, setLocale, t } from "./i18n/locale";
import type { Locale as SpreadsheetLocale } from "./i18n/locale.js";
import { FormulaBar } from "./ui/formulabar/FormulaBar";
import { CommentsPane } from "./ui/review/CommentsPane";
import { openWorkbookStatistics, protectWorkbookStructure } from "./ui/review/ReviewDialogs";
import { Ribbon } from "./ui/ribbon/Ribbon";
import { SheetTabs } from "./ui/sheettabs/SheetTabs";
import { StatusBar } from "./ui/statusbar/StatusBar";
import { PageLayoutCommands } from "./ui/layout/PageLayoutCommands";
import { openFunctionDialog } from "./ui/workspace/FunctionDialog";
import { Workspace } from "./ui/workspace/Workspace";
import { openZoomDialog } from "./ui/workspace/ZoomDialog";
import { validateSheetName } from "./model/Workbook";
import { DEFAULT_SHEET_ZOOM } from "./shared/sheetZoom";
export type { Locale as SpreadsheetLocale } from "./i18n/locale.js";

export type SpreadsheetToolbarButtons = Partial<Record<
  "new" | "open" | "save" | "print" | "undo" | "redo" | "language",
  boolean
>>;

export interface SpreadsheetOptions {
  locale?: SpreadsheetLocale;
  readOnly?: boolean;
  showBrowseMode?: boolean;
  toolbarButtons?: SpreadsheetToolbarButtons;
  onChange?: () => void;
  onSave?: (file: File) => void | Promise<void>;
  onLocaleChange?: (locale: SpreadsheetLocale) => void;
  onImportWarnings?: (warnings: readonly string[]) => void;
  onError?: (error: unknown) => void;
}

export interface Spreadsheet {
  open(file: File | Promise<File>): Promise<void>;
  exportFile(): Promise<File>;
  setReadOnly(readOnly: boolean): void;
  setLocale(locale: SpreadsheetLocale): void;
  setToolbarButtons(buttons: SpreadsheetToolbarButtons): void;
  destroy(): void;
}

let mounted = false;

export function createSpreadsheet(container: HTMLElement, options: SpreadsheetOptions = {}): Spreadsheet {
  if (mounted) throw new Error("A Spreadsheet editor is already mounted. Destroy it before mounting another.");
  if (!container.isConnected) throw new Error("Mount Spreadsheet in a connected element.");
  mounted = true;
  const listeners = new AbortController();
  const app = document.createElement("div");
  const overlays = document.createElement("div");
  overlays.className = "ho-sheet-overlays";
  const initialLocale = options.locale ?? "zh-CN";
  setLocale(initialLocale);
  app.lang = overlays.lang = initialLocale;
  container.append(app);
  document.body.append(overlays);
  app.className = "ho-sheet-app";
  app.innerHTML = `
    <div data-sheet-slot="ribbon"></div>
    <div data-sheet-slot="formulabar"></div>
    <input id="file-xlsx" type="file" accept=".xlsx,.xls,.csv" hidden />
    <div class="ho-sheet-body">
      <div data-sheet-slot="workspace"></div>
      <aside data-sheet-slot="comments-pane" hidden></aside>
      <button type="button" class="ho-sheet-browse-exit" aria-keyshortcuts="Escape" hidden></button>
    </div>
    <div data-sheet-slot="tabs"></div>
    <div data-sheet-slot="statusbar"></div>
  `;

  const ribbonHost = app.querySelector<HTMLElement>('[data-sheet-slot=ribbon]');
  const barHost = app.querySelector<HTMLElement>('[data-sheet-slot=formulabar]');
  const workbookInput = app.querySelector<HTMLInputElement>("#file-xlsx");
  const workspaceHost = app.querySelector<HTMLElement>('[data-sheet-slot=workspace]');
  const commentsHost = app.querySelector<HTMLElement>('[data-sheet-slot=comments-pane]');
  const tabsHost = app.querySelector<HTMLElement>('[data-sheet-slot=tabs]');
  const statusHost = app.querySelector<HTMLElement>('[data-sheet-slot=statusbar]');
  const exitBrowse = app.querySelector<HTMLButtonElement>(".ho-sheet-browse-exit");
  if (!ribbonHost || !barHost || !workbookInput || !workspaceHost || !commentsHost || !tabsHost || !statusHost || !exitBrowse) {
    throw new Error("app chrome missing");
  }
  mountLocalized(exitBrowse, () => {
    exitBrowse.textContent = t("退出浏览");
    exitBrowse.title = t("退出浏览 (Esc)");
  });

  const workspace = new Workspace(workspaceHost, { overlayHost: overlays, editorHost: app });
  const setBrowseMode = (on: boolean): void => {
    workspace.setBrowseMode(on);
    if (on) workspace.capture.focus({ preventScroll: true });
    else ribbonHost.querySelector<HTMLButtonElement>("[data-act=browse-mode]")?.focus({ preventScroll: true });
  };
  const commentsPane = new CommentsPane(commentsHost, workspace);
  workspace.onRequestComment = (compose) => commentsPane.open(compose);
  workspace.onRequestAppendRows = () => askAppendRows();
  workspace.onRequestRenameSheet = (index, currentName) => renameSheet(index, currentName);
  workspace.onRequestDropdownOptions = (current, apply) => askDropdownOptions(current, apply);
  const formulaBar = new FormulaBar(barHost, workspace, () => openFunctionDialog(workspace));
  const tabs = new SheetTabs(tabsHost, workspace);
  const statusBar = new StatusBar(statusHost, workspace);
  let saveRequest = 0;
  let openRequest = 0;

  const pageLayout = new PageLayoutCommands(workspace);
  const ribbon = new Ribbon(ribbonHost, {
    changeLanguage: () => changeLocale(getLocale() === "en" ? "zh-CN" : "en"),
    enterBrowseMode: options.showBrowseMode ? () => setBrowseMode(true) : undefined,
    homeCommand: (command) => workspace.homeCommands.run(command),
    formulaCommand: (command) => {
      switch (command) {
        case "insert": openFunctionDialog(workspace); break;
        case "show": workspace.toggleShowFormulas(); break;
        case "calculate-now": workspace.calculateFormulas(false); break;
        case "calculate-sheet": workspace.calculateFormulas(true); break;
      }
    },
    pageLayoutCommand: (command) => pageLayout.run(command),
    pageLayoutField: (field, value) => pageLayout.change(field, value),
    reviewNotes: () => workspace.noteReviewState(),
    reviewComments: () => {
      const cell = workspace.commentSelection();
      const sheet = workspace.sheet();
      return { canCreate: cell.allowCreate, canDelete: cell.allowDelete, paneOpen: commentsPane.visible,
        hasComments: workspace.commentsOnSheet().some(({ ri }) => !sheet.isRowHidden(ri)) };
    },
    reviewCommand: (command) => {
      switch (command) {
        case "statistics": openWorkbookStatistics(workspace); break;
        case "comment-new": commentsPane.open(true); break;
        case "comment-delete": {
          const { ri, ci, thread } = workspace.commentSelection();
          if (thread) workspace.updateComment(workspace.sheet(), ri, ci, thread);
          break;
        }
        case "comment-prev":
        case "comment-next":
          if (workspace.navigateComment(command === "comment-prev" ? -1 : 1)) commentsPane.open();
          break;
        case "comments-show": commentsPane.toggle(); break;
        case "note-edit": workspace.editNote(); break;
        case "note-delete": workspace.deleteNote(); break;
        case "note-prev": workspace.navigateNote(-1); break;
        case "note-next": workspace.navigateNote(1); break;
        case "note-show": workspace.toggleCurrentNote(); break;
        case "notes-all": workspace.toggleAllNotes(); break;
        case "protect-book": protectWorkbookStructure(workspace); break;
        case "protect-sheet": workspace.toggleSheetProtection(); break;
        case "read-only": workspace.setReadOnly(!workspace.isReadOnly()); break;
        case "recommend-read-only": workspace.toggleReadOnlyRecommendation(); break;
      }
    },
    viewCommand: (command) => {
      switch (command) {
        case "zoom": openZoomDialog(workspace); break;
        case "zoom-reset": workspace.setSheetZoom(DEFAULT_SHEET_ZOOM); break;
        case "zoom-selection": workspace.zoomToSelection(); break;
        case "freeze-panes": workspace.toggleFreeze(); break;
        case "freeze-top": workspace.setFrozenPanes(1, 0); break;
        case "freeze-first": workspace.setFrozenPanes(0, 1); break;
      }
    },
    viewField: (field, value) => {
      if (field === "formulaBar" && typeof value === "boolean") workspace.setFormulaBarVisible(value);
    },
    insertChart: (kind) => workspace.insertChart(kind),
    editChart: () => workspace.editSelectedChart(),
    deleteChart: () => workspace.deleteSelectedChart(),
    applyFormat: (action) => workspace.applyFormat(action),
    applyBorder: (mode) => workspace.applyBorder(mode),
    setBorderLine: (line) => workspace.setBorderLine(line),
    setBorderColor: (color) => workspace.setBorderColor(color),
    setBorderTool: (tool) => workspace.setBorderTool(tool),
    openMoreBorders: () => workspace.openCellFormat("border"),
    undo: () => {
      workspace.history.undo();
      workspace.emitUi();
    },
    redo: () => {
      workspace.history.redo();
      workspace.emitUi();
    },
    newBlank: () => {
      openRequest += 1;
      saveRequest += 1;
      workspace.newBlank();
      statusBar.setSaveStatus("");
    },
    openFile: () => workbookInput.click(),
    saveFile: () => void saveWorkbook(),
    print: () => workspace.printPreview(),
    find: () => workspace.openFind("find"),
    openReplace: () => workspace.openFind("replace"),
    merge: () => workspace.mergeSelection(),
    unmerge: () => workspace.unmergeSelection(),
    insertImage: () => workspace.pickImage(),
    toggleAutoFilter: () => workspace.toggleAutoFilter(),
    toggleFreeze: () => workspace.toggleFreeze(),
    insertFunction: (name) => workspace.insertFunction(name),
    togglePaintFormat: () => workspace.togglePaintFormat(),
    appendRowsBelow: () => askAppendRows(),
    formatState: () => workspace.formatState(),
    setEditControlEnabled: (on) => workspace.setEditControlEnabled(on),
    setSelectionTextEdit: () => workspace.setSelectionTextEdit(),
    requestDropdownOptions: () => workspace.requestDropdownOptions(),
    setSelectionSwitch: () => workspace.setSelectionControl({ kind: "switch" }),
    clearSelectionEditable: () => workspace.setSelectionEditable(false),
  });

  if (options.toolbarButtons) ribbon.setToolbarButtons(options.toolbarButtons);

  workspace.onUi(() => {
    const browsing = workspace.isBrowsing();
    app.classList.toggle("is-browsing", browsing);
    exitBrowse.hidden = !browsing;
    ribbon.sync();
    commentsPane.sync();
    barHost.hidden = browsing ||
      (!workspace.formulaBarVisible && workspace.formulaSession?.source !== "bar");
    formulaBar.sync();
    tabs.sync();
    statusBar.sync();
  });

  exitBrowse.addEventListener("click", () => setBrowseMode(false), { signal: listeners.signal });
  app.addEventListener("keydown", (event) => {
    if (event.key !== "Escape" || event.defaultPrevented || event.isComposing || !workspace.isBrowsing()) return;
    event.preventDefault();
    setBrowseMode(false);
  }, { signal: listeners.signal });

  if (options.readOnly) workspace.setReadOnly(true);
  if (options.onChange) workspace.onChange(options.onChange);

  function owns(target: EventTarget | null): boolean {
    return target instanceof Node && (app.contains(target) || overlays.contains(target));
  }

  window.addEventListener("keydown", (event) => {
    if (!owns(event.target) || event.defaultPrevented || event.isComposing || !(event.metaKey || event.ctrlKey)) return;
    switch (event.key.toLowerCase()) {
      case "s":
        event.preventDefault();
        if (!event.repeat) void saveWorkbook();
        break;
      case "p":
        event.preventDefault();
        workspace.printPreview();
        break;
    }
  }, { capture: true, signal: listeners.signal });

  workbookInput.addEventListener("change", () => {
    const file = workbookInput.files?.[0];
    workbookInput.value = "";
    if (file) void open(file).catch(reportOpenError);
  }, { signal: listeners.signal });

  function checkOpen(request: number): void {
    if (request !== openRequest || listeners.signal.aborted) {
      throw new DOMException("The operation was cancelled", "AbortError");
    }
  }

  async function open(source: File | Promise<File>): Promise<void> {
    const request = ++openRequest;
    checkOpen(request);
    workspace.cancelOpen();
    const statusRequest = ++saveRequest;
    statusBar.setSaveStatus(source instanceof File
      ? (/\.csv$/i.test(source.name) ? "正在打开 CSV…" : "正在打开 Excel…")
      : "正在打开示例工作簿…");
    try {
      const file = await source;
      checkOpen(request);
      if (!/\.(xlsx|xls|csv)$/i.test(file.name)) throw new Error(t("请选择 .xlsx、.xls 或 .csv 文件。"));
      await workspace.loadFile(file);
      checkOpen(request);
      const warnings = workspace.workbook.importWarnings.map((warning) => t(warning));
      if (warnings.length) {
        if (options.onImportWarnings) options.onImportWarnings(warnings);
        else if (/\.xlsx$/i.test(file.name)) window.alert(warnings.join("\n"));
        else window.alert(t("已打开旧版 Excel 工作簿。以下内容在查看或保存为 .xlsx 时可能有变化：\n\n{0}", warnings.join("\n")));
      }
    } finally {
      if (statusRequest === saveRequest) statusBar.setSaveStatus("");
    }
  }

  function reportOpenError(error: unknown): void {
    if (listeners.signal.aborted || (error instanceof DOMException && error.name === "AbortError")) return;
    if (options.onError) options.onError(error);
    else window.alert(error instanceof Error ? error.message : t("打开工作簿失败。"));
  }

  function changeLocale(locale: SpreadsheetLocale): void {
    if (listeners.signal.aborted || locale === getLocale()) return;
    setLocale(locale);
    app.lang = overlays.lang = locale;
    refreshLocalizedUI();
    ribbon.refreshLocale();
    formulaBar.refreshLocale();
    commentsPane.refreshLocale();
    workspace.refreshLocale();
    options.onLocaleChange?.(locale);
  }

  function askAppendRows(): void {
    const raw = window.prompt(t("在选区下方追加的行数"), "1");
    if (raw == null) {
      return;
    }
    const count = Number(raw);
    if (!Number.isFinite(count) || count < 1) {
      window.alert(t("请输入大于 0 的行数"));
      return;
    }
    workspace.appendRowsBelow(count);
  }

  function renameSheet(index: number, currentName: string): void {
    const sheet = workspace.workbook.sheets[index];
    if (!sheet || !workspace.canChangeSheetTabs()) return;
    formulaBar.commitIfEditing();
    workspace.commitEdit("none");
    const dialog = document.createElement("dialog");
    dialog.className = "ho-sheet-page-dialog ho-sheet-rename-dialog";
    dialog.setAttribute("aria-label", t("重命名工作表"));
    dialog.innerHTML = `
      <form>
        <h2>${t("重命名工作表")}</h2>
        <label>${t("工作表名称")} <input type="text" autocomplete="off"></label>
        <p class="ho-sheet-page-error" role="status"></p>
        <footer><button type="button" data-cancel>${t("取消")}</button><button type="submit">${t("确定")}</button></footer>
      </form>
    `;
    const input = dialog.querySelector("input")!;
    const feedback = dialog.querySelector(".ho-sheet-page-error")!;
    input.value = currentName;
    input.addEventListener("input", () => {
      feedback.textContent = "";
      input.removeAttribute("aria-invalid");
    });
    dialog.querySelector("form")!.addEventListener("submit", (event) => {
      event.preventDefault();
      const currentIndex = workspace.workbook.sheets.indexOf(sheet);
      if (currentIndex < 0) {
        dialog.close();
        return;
      }
      const error = validateSheetName(input.value, workspace.workbook.sheets, currentIndex);
      if (error) {
        feedback.textContent = error;
        input.setAttribute("aria-invalid", "true");
        input.focus();
        return;
      }
      if (workspace.renameSheet(currentIndex, input.value)) dialog.close();
    });
    dialog.querySelector("[data-cancel]")!.addEventListener("click", () => dialog.close());
    dialog.addEventListener("close", () => dialog.remove(), { once: true });
    overlays.append(dialog);
    dialog.showModal();
    input.focus();
    input.select();
  }

  function askDropdownOptions(current: string[], apply: (options: string[]) => void): void {
    const raw = window.prompt(t("下拉选项，一行一个"), current.join("\n"));
    if (raw == null) {
      return;
    }
    const options = raw.split(/\r?\n/).map((line) => line.trim()).filter(Boolean);
    if (!options.length) {
      window.alert(t("至少填写一个选项"));
      return;
    }
    apply(options);
  }

  async function exportFile(): Promise<File> {
    if (listeners.signal.aborted) throw new DOMException("The editor was destroyed", "AbortError");
    if (workspace.isReadOnly()) throw new Error(t("当前处于只读模式。"));
    formulaBar.commitIfEditing();
    workspace.commitEdit("none");
    if (workspace.saveFormat === "csv") {
      const csv = workspace.exportCsv();
      return new File([csv], workspace.caption, { type: csv.type });
    }
    const name = workspace.caption.replace(/\.(xlsx|xls|csv)$/i, "") + ".xlsx";
    const xlsx = await workspace.exportXlsx();
    if (listeners.signal.aborted) throw new DOMException("The editor was destroyed", "AbortError");
    return new File([xlsx], name, { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
  }

  let statusTimer = 0;

  async function saveWorkbook(): Promise<void> {
    if (workspace.isReadOnly()) return;
    const csv = workspace.saveFormat === "csv";
    if (csv && workspace.workbook.sheets.length > 1 &&
      !window.confirm(t("CSV 只保存当前工作表「{0}」的值。是否继续？", workspace.sheet().name))) return;
    const request = ++saveRequest;
    statusBar.setSaveStatus(csv ? "正在生成 CSV…" : "正在生成 Excel…");
    try {
      const file = await exportFile();
      if (request !== saveRequest || listeners.signal.aborted) return;
      if (options.onSave) await options.onSave(file);
      else downloadFile(file);
      if (request === saveRequest && !listeners.signal.aborted) {
        statusBar.setSaveStatus(options.onSave ? "已保存" : "已开始下载");
        window.clearTimeout(statusTimer);
        statusTimer = window.setTimeout(() => {
          if (request === saveRequest) statusBar.setSaveStatus("");
        }, 4000);
      }
    } catch (error) {
      if (request !== saveRequest || listeners.signal.aborted) return;
      statusBar.setSaveStatus("保存失败", true);
      if (options.onError) options.onError(error);
      else window.alert(error instanceof Error ? error.message : t("保存工作簿失败。"));
    }
  }

  return {
    open,
    exportFile,
    setReadOnly: (on) => { if (!listeners.signal.aborted) workspace.setReadOnly(on); },
    setLocale: changeLocale,
    setToolbarButtons: (buttons) => { if (!listeners.signal.aborted) ribbon.setToolbarButtons(buttons); },
    destroy: () => {
      if (listeners.signal.aborted) return;
      listeners.abort();
      window.clearTimeout(statusTimer);
      tabs.destroy();
      statusBar.destroy();
      ribbon.destroy();
      workspace.destroy();
      for (const dialog of overlays.querySelectorAll<HTMLDialogElement>("dialog[open]")) dialog.close();
      overlays.remove();
      app.remove();
      mounted = false;
    },
  };

}

function downloadFile(file: File): void {
  const url = URL.createObjectURL(file);
  const link = document.createElement("a");
  link.href = url;
  link.download = file.name;
  link.click();
  URL.revokeObjectURL(url);
}
