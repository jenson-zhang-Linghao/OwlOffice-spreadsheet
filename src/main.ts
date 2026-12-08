import { getLocale, refreshLocalizedUI, setLocale, t, type Locale } from "./i18n/locale";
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
import "./styles/workspace.css";
import "./styles/ribbon.css";
import "./styles/chart.css";
import "./styles/contextmenu.css";
import "./styles/filter.css";
import "./styles/note.css";
import "./styles/comments.css";
import "./styles/control.css";
import "./styles/print.css";
import "./styles/find.css";

const initialLocale: Locale = document.documentElement.lang === "en" ? "en" : "zh-CN";
const siteRoot = new URL(initialLocale === "en" ? "../" : "./", location.href);
setLocale(initialLocale);

const app = document.getElementById("app");
if (!app) {
  throw new Error("missing #app");
}

app.className = "ho-sheet-app";
app.innerHTML = `
  <div id="ribbon"></div>
  <div id="formulabar"></div>
  <input id="file-xlsx" type="file" accept=".xlsx,.xls,.csv" hidden />
  <div class="ho-sheet-body">
    <div id="workspace"></div>
    <aside id="comments-pane" hidden></aside>
  </div>
  <div id="tabs"></div>
  <div id="statusbar"></div>
`;

const ribbonHost = app.querySelector<HTMLElement>("#ribbon");
const barHost = app.querySelector<HTMLElement>("#formulabar");
const workbookInput = app.querySelector<HTMLInputElement>("#file-xlsx");
const workspaceHost = app.querySelector<HTMLElement>("#workspace");
const commentsHost = app.querySelector<HTMLElement>("#comments-pane");
const tabsHost = app.querySelector<HTMLElement>("#tabs");
const statusHost = app.querySelector<HTMLElement>("#statusbar");
if (!ribbonHost || !barHost || !workbookInput || !workspaceHost || !commentsHost || !tabsHost || !statusHost) {
  throw new Error("app chrome missing");
}

const workspace = new Workspace(workspaceHost);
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
  changeLanguage: () => {
    const next = getLocale() === "en" ? "zh-CN" : "en";
    const target = new URL(next === "en" ? "en/" : "./", siteRoot);
    target.search = location.search;
    target.hash = location.hash;
    window.history.replaceState(window.history.state, "", target);
    document.documentElement.lang = next;
    document.title = next === "en" ? "Spreadsheet Editor | hump-office Spreadsheet" : "在线表格工作区 | hump-office Spreadsheet";
    setLocale(next);
    refreshLocalizedUI();
    ribbon.refreshLocale();
    formulaBar.refreshLocale();
    commentsPane.refreshLocale();
    workspace.refreshLocale();
  },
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
    workspace.newBlank();
    openRequest += 1;
    saveRequest += 1;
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

workspace.onUi(() => {
  ribbon.sync();
  commentsPane.sync();
  barHost.hidden = !workspace.formulaBarVisible && workspace.formulaSession?.source !== "bar";
  formulaBar.sync();
  tabs.sync();
  statusBar.sync();
});

window.addEventListener("resize", () => workspace.render());
window.addEventListener("keydown", (event) => {
  if (!event.defaultPrevented && !event.isComposing &&
    (event.metaKey || event.ctrlKey) && event.key.toLowerCase() === "s") {
    event.preventDefault();
    if (!event.repeat) void saveWorkbook();
  }
}, true);
window.addEventListener("keydown", (event) => {
  if (!event.defaultPrevented && (event.metaKey || event.ctrlKey) && event.key.toLowerCase() === "p") {
    event.preventDefault();
    workspace.printPreview();
  }
});

workbookInput.addEventListener("change", () => {
  const file = workbookInput.files?.[0];
  workbookInput.value = "";
  if (!file) return;
  if (!/\.(xlsx|xls|csv)$/i.test(file.name)) {
    window.alert(t("请选择 .xlsx、.xls 或 .csv 文件。"));
    return;
  }
  void openWorkbook(file, /\.csv$/i.test(file.name) ? "正在打开 CSV…" : "正在打开 Excel…");
});

if (new URLSearchParams(window.location.search).get("demo") === "sales") {
  const demoFile = initialLocale === "en" ? "sales-overview-en.xlsx" : "sales-overview.xlsx";
  const demoName = t("年度销售示例.xlsx");
  void openWorkbook(async () => {
    const response = await fetch(new URL(`demo/${demoFile}`, siteRoot));
    if (!response.ok) throw new Error(t("示例工作簿加载失败，请刷新页面重试。"));
    return new File([await response.blob()], demoName);
  }, "正在打开示例工作簿…");
}

async function openWorkbook(source: File | (() => Promise<File>), loadingMessage: string): Promise<void> {
  const request = ++openRequest;
  const statusRequest = ++saveRequest;
  statusBar.setSaveStatus(loadingMessage);
  try {
    const file = typeof source === "function" ? await source() : source;
    if (request !== openRequest) return;
    await workspace.loadFile(file);
    if (request === openRequest && workspace.workbook.importWarnings.length) {
      window.alert(t("已打开旧版 Excel 工作簿。以下内容在查看或保存为 .xlsx 时可能有变化：\n\n{0}", workspace.workbook.importWarnings.map((warning) => t(warning)).join("\n")));
    }
  } catch (error) {
    if (request === openRequest && !(error instanceof DOMException && error.name === "AbortError")) {
      window.alert(error instanceof Error ? error.message : t("打开工作簿失败。"));
    }
  } finally {
    if (statusRequest === saveRequest) statusBar.setSaveStatus("");
  }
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
  document.body.append(dialog);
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

async function saveWorkbook(): Promise<void> {
  if (workspace.isReadOnly()) return;
  formulaBar.commitIfEditing();
  workspace.commitEdit("none");
  const csv = workspace.saveFormat === "csv";
  if (csv && workspace.workbook.sheets.length > 1 &&
    !window.confirm(t("CSV 只保存当前工作表「{0}」的值。是否继续？", workspace.sheet().name))) return;
  const name = csv ? workspace.caption : workspace.caption.replace(/\.(xlsx|xls|csv)$/i, "") + ".xlsx";
  const request = ++saveRequest;
  statusBar.setSaveStatus(csv ? "正在生成 CSV…" : "正在生成 Excel…");
  try {
    const blob = csv ? workspace.exportCsv() : new Blob([await workspace.exportXlsx()], {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    });
    downloadBlob(blob, name);
    if (request === saveRequest) {
      statusBar.setSaveStatus("已开始下载");
      window.setTimeout(() => {
        if (request === saveRequest) statusBar.setSaveStatus("");
      }, 4000);
    }
  } catch (error) {
    if (request === saveRequest) statusBar.setSaveStatus("保存失败", true);
    window.alert(error instanceof Error ? error.message : t("保存工作簿失败。"));
  }
}

function downloadBlob(blob: Blob, name: string): void {
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = name;
  link.click();
  URL.revokeObjectURL(url);
}
