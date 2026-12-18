import { openCriteria } from "../data/RuleDialogs";
import { t } from "../../i18n/locale";
import { copyCellComment, sheetComments, type AnchoredComment, type CellComment } from "../../model/CellComment";
import { AddImageCommand } from "../../edit/AddImageCommand";
import { invalidEntry, validationFormula, type IncomingCell } from "../../edit/dataValidation";
import { isCustomFilter } from "../../model/FilterCondition";
import { ApplyAutoFilterCommand } from "../../edit/ApplyAutoFilterCommand";
import { ApplyBorderCommand, expandBorderRange, type BorderPattern } from "../../edit/ApplyBorderCommand";
import type { BorderLine, BorderTool } from "../../model/BorderLines";
import { ReplaceCellsCommand, type CellReplacement } from "../../edit/ReplaceCellsCommand";
import { translateFormula } from "../../edit/fillSeries";
import { ApplyCellPatchesCommand } from "../../edit/ApplyCellPatchesCommand";
import { ChangeChartCommand } from "../../edit/ChangeChartCommand";
import { ClearRangeCommand } from "../../edit/ClearRangeCommand";
import { Clipboard } from "../../edit/Clipboard";
import { DeleteColumnCommand } from "../../edit/DeleteColumnCommand";
import { DeleteImageCommand } from "../../edit/DeleteImageCommand";
import { DeleteRowCommand } from "../../edit/DeleteRowCommand";
import type { EditHost } from "../../edit/EditHost";
import type { BorderMode, FormatAction } from "../../edit/FormatAction";
import { FillCommand } from "../../edit/FillCommand";
import { History } from "../../edit/History";
import { InsertColumnCommand } from "../../edit/InsertColumnCommand";
import { InsertRowCommand } from "../../edit/InsertRowCommand";
import { MergeCommand } from "../../edit/MergeCommand";
import { PaintFormatCommand } from "../../edit/PaintFormatCommand";
import { PasteCommand } from "../../edit/PasteCommand";
import { ResizeCommand, captureDimensionSizes, setDimensionSizes, type DimensionAxis, type DimensionSizes } from "../../edit/ResizeCommand";
import { SetCellMarksCommand } from "../../edit/SetCellMarksCommand";
import { SetCellCommentCommand } from "../../edit/SetCellCommentCommand";
import { SetCellNoteCommand } from "../../edit/SetCellNoteCommand";
import { SetCellStyleCommand } from "../../edit/SetCellStyleCommand";
import { SetCellTextCommand } from "../../edit/SetCellTextCommand";
import { SetFreezeCommand } from "../../edit/SetFreezeCommand";
import { ToggleAutoFilterCommand } from "../../edit/ToggleAutoFilterCommand";
import { UnmergeCommand } from "../../edit/UnmergeCommand";
import { UpdateImageCommand } from "../../edit/UpdateImageCommand";
import { ContextMenu, type ContextMenuKind, type MenuAction } from "../contextmenu/ContextMenu";
import { internalLinkLocation, validationOptions } from "../../formula/validationOptions";
import { listValidationAt, validationAt } from "../../model/WorkbookMetadata";
import { HomeCommands } from "./HomeCommands";
import { openCellFormatDialog } from "./CellFormatDialog";
import {
  applyPointRef,
  cycleFormulaReference,
  isFormulaText,
  nudgeFormulaRange,
  refAtCursor,
  rewriteFormulaRef,
  type FormulaEditState,
} from "../../formula/formulaEdit";
import { scanFormulaRefs, type FormulaRef } from "../../formula/formulaRefs";
import { canInsertFormulaReference } from "../../formula/formulaAssistance";
import { FormulaAssist } from "../formulabar/FormulaAssist";
import { FORMULA_ITEMS, formulaStub } from "../../formula/FormulaInsert";
import { FormulaEngine } from "../../formula/FormulaEngine";
import { writeCsvSheet } from "../../io/csv/writeCsvSheet";
import { WorkbookReader } from "../../io/json/WorkbookReader";
import { WorkbookWriter } from "../../io/json/WorkbookWriter";
import { cellDisplay, cellEditText, cellNoteText, cloneCell, isFormula } from "../../model/Cell";
import {
  hitDropdownControl,
  hitSwitchControl,
  isSwitchOn,
  switchCellText,
  type CellControl,
} from "../../model/CellControl";
import { CellRange } from "../../model/CellRange";
import { cloneStyle, DEFAULT_STYLE, styleFontCss, type CellStyle } from "../../model/CellStyle";
import { cellIsFormula } from "../../model/InputParse";
import { bumpDecimalPlaces, isNumericDisplayFormat, isTextFormat } from "../../model/NumberFormat";
import { readPageLayout, type PageLayout, type PageLayoutPatch } from "../../model/PageLayout";
import { hasExplicitBreak, wrapLines } from "../../render/textLayout";
import { CellBadges, type ReconcileBadge } from "../../model/CellBadges";
import {
  cellMarkBadgeReserve,
  cloneMark,
  isEmptyMark,
  marksEqual,
  parsePriorityMark,
  parseShapeMark,
  parseVerdictMark,
  type CellMark,
  type CellPriorityMark,
  type CellShapeMark,
  type CellVerdictMark,
  type MarkedCellRange,
} from "../../model/CellMarks";
import type { Sheet } from "../../model/Sheet";
import { currentRegion } from "../../model/SheetRegion";
import { CHART_TYPES, guessChartSource, MIN_CHART_HEIGHT, MIN_CHART_WIDTH, parseChartRange, recommendChart, resolveChartData, type ChartKind, type SheetChart } from "../../model/SheetChart";
import type { WorkbookJson } from "../../model/SheetJson";
import { Workbook } from "../../model/Workbook";
import type { ImageRect, SheetImageOptions } from "../../model/SheetImage";
import type { FillAxis } from "../../selection/FillHandle";
import { Draw } from "../../render/Draw";
import { cellScreenXY } from "../../render/FreezePane";
import { imageCache } from "../../render/image/ImageCache";
import { SheetPainter } from "../../render/SheetPainter";
import { HitTester } from "../../selection/HitTester";
import { Selection } from "../../selection/Selection";
import {
  DEFAULT_IMAGE_MAX,
  HEADER_HEIGHT,
  INDEX_WIDTH,
  MIN_COL_WIDTH,
  MIN_ROW_HEIGHT,
  SCROLLBAR_SIZE,
} from "../../shared/constants";
import { SheetScrollbar } from "./SheetScrollbar";
import { expr2xy, xy2expr } from "../../shared/alphabet";
import { DEFAULT_SHEET_ZOOM, normalizeSheetZoom } from "../../shared/sheetZoom";
import { CELL_MARKS_SHEET } from "../../io/xlsx/cellMarks";
import { CHECKMARKS_SHEET } from "../../io/xlsx/checkmarks";
import { PrintPreview } from "../../print/PrintPreview";
import { FindDialog } from "../find/FindDialog";
import { ChartEditor } from "../chart/ChartEditor";
import { ChartLayer } from "../chart/ChartLayer";
import { CellSelectDropdown } from "../control/CellSelectDropdown";
import { FilterDropdown } from "../filter/FilterDropdown";
import { NoteEditor } from "../note/NoteEditor";
import { NoteLayer } from "../note/NoteLayer";
import { NoteTip } from "../note/NoteTip";
import { InputController } from "../input/InputController";
import { PointerController } from "../pointer/PointerController";
import { editorBoxSize } from "./editorBox";


export type PasteMode = "all" | "values" | "formulas" | "format" | "transpose";

type WorkbookFormat = "csv" | "xlsx" | "xls";

export class Workspace implements EditHost {
  workbook = Workbook.blank();
  readonly history = new History(() => !this.isReadOnly());
  readonly selection = new Selection();
  private sheetViews = new WeakMap<Sheet, { selection: Selection; left: number; top: number }>();
  private previewZooms = new WeakMap<Sheet, number>();
  private readOnlyMode = false;
  private browseMode = false;
  private openedReadOnly = false;
  readonly cellBadges = new CellBadges();
  readonly clipboard = new Clipboard();
  readonly engineInst = new FormulaEngine();
  readonly homeCommands = new HomeCommands(this);
  editing = false;
  private initialEditText = "";
  onImportProgress?: import("../../io/workbookImport").ImportProgress;
  confirmFileReplace?: () => boolean;

  hasPendingCellEdit(): boolean {
    return this.editing && this.editor.value !== this.initialEditText;
  }
  formulaBarCommit: (() => void) | null = null;
  formulaBarApply: ((text: string, cursor: number) => void) | null = null;
  formulaBarCancel: (() => void) | null = null;
  formulaBarExpand: (() => void) | null = null;
  formulaSession: FormulaEditState | null = null;
  readonly formulaAssist: FormulaAssist;
  readonly root: HTMLElement;
  readonly editorHost: HTMLElement;
  readonly overlayHost: HTMLElement;
  private readonly editorMeasure = document.createElement("canvas").getContext("2d")!;
  readonly scroll: HTMLElement;
  private readonly grid: HTMLElement;
  private readonly sizer: HTMLElement;
  private readonly vbar: SheetScrollbar;
  private readonly hbar: SheetScrollbar;
  private readonly canvas: HTMLCanvasElement;
  private readonly chartLayer: ChartLayer;
  private readonly chartEditor: ChartEditor;
  private chartDataRevision = 0;
  readonly editor: HTMLTextAreaElement;
  readonly capture: HTMLInputElement;
  readonly draw: Draw;
  private readonly painter = new SheetPainter();
  readonly hit = new HitTester();
  private readonly pointer: PointerController;
  private readonly input: InputController;
  private readonly uiListeners: Array<() => void> = [];
  private readonly changeListeners: Array<(viewOnly: boolean) => void> = [];
  private readonly writer = new WorkbookWriter();
  private readonly reader = new WorkbookReader();
  private openingWorkbook?: AbortController;
  private readonly menu: ContextMenu;
  readonly templateMode: boolean;
  private readonly filterMenu: FilterDropdown;
  private readonly cellSelect: CellSelectDropdown;
  private commentList?: { sheet: Sheet; revision: number; entries: AnchoredComment[] };
  onRequestComment: ((compose: boolean) => void) | null = null;
  private readonly noteEditor: NoteEditor;
  private readonly noteLayer: NoteLayer;
  private readonly noteTip: NoteTip;
  private readonly printUi: PrintPreview;
  formulaBarVisible = true;
  private readonly recentFunctions: string[] = [];
  private readonly stopImageReady: () => void;
  private readonly findUi = new FindDialog(this);
  onRequestDropdownOptions: ((current: string[], apply: (options: string[]) => void) => void) | null = null;
  private resizeDrag?: { sheet: Sheet; axis: DimensionAxis; initial: number; before: DimensionSizes; size?: number };
  private focusTimer = 0;
  private readonly resizeObserver: ResizeObserver;
  selectedImageId: number | undefined;
  private paintFormat: { sheet: Sheet; range: CellRange; styles: Array<Array<CellStyle | undefined>> } | null = null;
  private workbookCaption?: string;
  private originalXls?: File;
  private workbookSaveFormat: WorkbookFormat = "xlsx";

  get caption(): string {
    return this.workbookCaption ?? t("未命名工作簿");
  }

  get saveFormat(): WorkbookFormat {
    return this.workbookSaveFormat;
  }
  captionMeta: Array<{ label: string; value: string }> = [];
  onHistoryPersist?: () => void;
  fillPreview?: CellRange;
  borderTool?: BorderTool;
  private borderLine: BorderLine = "thin";
  private borderColor = "#000000";
  private lastBorder: BorderMode = "all";

  constructor(host: HTMLElement, options?: { templateMode?: boolean; overlayHost?: HTMLElement; editorHost?: HTMLElement }) {
    this.templateMode = options?.templateMode === true;
    this.root = host;
    this.editorHost = options?.editorHost ?? host;
    this.overlayHost = options?.overlayHost ?? document.body;
    this.menu = new ContextMenu((action, value) => this.onMenu(action, value), this.overlayHost);
    const findSheet = (name: string) => this.workbook.sheetNamed(name);
    this.chartEditor = new ChartEditor(findSheet, this.overlayHost, () => this.saveFormat === "xls");
    this.printUi = new PrintPreview(findSheet, this.overlayHost);
    this.filterMenu = new FilterDropdown(this.overlayHost);
    this.cellSelect = new CellSelectDropdown(this.overlayHost);
    this.formulaAssist = new FormulaAssist(this.overlayHost);
    this.noteEditor = new NoteEditor(this.overlayHost);
    this.noteTip = new NoteTip(this.overlayHost);
    host.classList.add("ho-sheet-workspace");
    host.innerHTML = `
      <div class="ho-sheet-viewport">
        <div class="ho-sheet-grid">
          <div class="ho-sheet-scroll"></div>
          <canvas class="ho-sheet-canvas"></canvas>
          <textarea class="ho-sheet-editor" spellcheck="false" autocomplete="off" wrap="off"></textarea>
          <input class="ho-sheet-capture" spellcheck="false" autocomplete="off" />
        </div>
      </div>
    `;
    this.grid = host.querySelector(".ho-sheet-grid")!;
    this.scroll = host.querySelector(".ho-sheet-scroll")!;
    this.sizer = document.createElement("div");
    this.sizer.className = "ho-sheet-sizer";
    this.scroll.append(this.sizer);
    this.canvas = host.querySelector(".ho-sheet-canvas")!;
    this.editor = host.querySelector(".ho-sheet-editor")!;
    this.capture = host.querySelector(".ho-sheet-capture")!;
    this.editor.addEventListener("input", () => { if (this.editing) this.placeEditor(); });
    const syncCaret = () => {
      if (this.editing) this.updateFormulaEdit(this.editor.value, this.editor.selectionStart);
    };
    for (const event of ["input", "click", "keyup", "select"]) this.editor.addEventListener(event, syncCaret);
    this.formulaAssist.connect(this.editor);
    this.draw = new Draw(this.canvas);
    this.chartLayer = new ChartLayer(
      this.grid,
      () => this.canMutateStructure(),
      (chart) => this.configureChart(chart),
      (chart) => this.removeChart(chart),
      (chart, bounds) => this.moveChart(chart, bounds),
      () => {
        if (this.selectedChart() && this.selectedImageId !== undefined) {
          this.selectedImageId = undefined;
          this.render();
        }
        this.emitUi();
        if (!this.selectedChart()) this.focusCapture();
      },
      (name) => this.workbook.sheetNamed(name),
    );
    this.noteLayer = new NoteLayer(this.grid);
    this.scroll.addEventListener("pointerdown", () => this.chartLayer.select());
    this.pointer = new PointerController(this);
    this.input = new InputController(this);
    this.pointer.attach(this.scroll);
    this.input.attach(this.root);
    this.filterMenu.onCustom = ci => {
      const filter = this.sheet().autoFilter;
      if (this.canMutateStructure() && filter.active()) openCriteria(this, filter.range(), ci);
    };
    this.filterMenu.onClose = () => this.focusGrid();
    this.filterMenu.onOk = (ci, order, values) => {
      if (!this.canMutateStructure()) return;
      if (order) {
        const sheet = this.sheet();
        const range = sheet.autoFilter.range();
        range.sri += 1;
        if (range.sri > range.eri) return;
        if (sheet.protected || !this.canEditRange(range)) return this.onLockedEdit?.();
        if (sheet.merges.intersects(range)) return window.alert(t("排序区域含合并单元格，请先取消合并。"));
      }
      this.history.do(new ApplyAutoFilterCommand(this, ci, order, values));
    };
    this.cellSelect.onPick = (value) => {
      this.setCellText(value);
    };
    this.noteEditor.onSave = (ri, ci, text) => this.setCellNote(ri, ci, text);
    this.noteEditor.onDelete = (ri, ci) => this.setCellNote(ri, ci, "");
    this.vbar = new SheetScrollbar(true, {
      viewSize: () => this.root.clientHeight - SCROLLBAR_SIZE,
      contentSize: () => this.scrollExtent("height"),
      scrollPos: () => this.scroll.scrollTop * this.zoomFactor(),
      setScroll: (pos) => {
        this.scroll.scrollTop = pos / this.zoomFactor();
      },
    });
    this.hbar = new SheetScrollbar(false, {
      viewSize: () => this.root.clientWidth - SCROLLBAR_SIZE,
      contentSize: () => this.scrollExtent("width"),
      scrollPos: () => this.scroll.scrollLeft * this.zoomFactor(),
      setScroll: (pos) => {
        this.scroll.scrollLeft = pos / this.zoomFactor();
      },
    });
    const corner = document.createElement("div");
    corner.className = "ho-sheet-bar-corner";
    host.append(this.vbar.el, this.hbar.el, corner);
    this.scroll.addEventListener("scroll", this.onScroll);
    window.addEventListener("resize", this.onResize);
    this.resizeObserver = new ResizeObserver(this.onResize);
    this.resizeObserver.observe(this.root);
    this.stopImageReady = imageCache.onReady(() => {
      this.render();
      this.printUi.refresh();
    });
    this.history.onPersist = () => this.onHistoryPersist?.();
    this.history.onStackChange = () => { this.originalXls = undefined; this.emitUi(); };
    this.newBlank();
  }

  commitFormulaBar(): void {
    if (this.formulaSession) {
      return;
    }
    this.formulaBarCommit?.();
  }

  isFormulaEditing(): boolean {
    return !!this.formulaSession;
  }

  formulaPaintRefs(): FormulaRef[] {
    const session = this.formulaSession;
    if (!session || !isFormulaText(session.text)) {
      return [];
    }
    const active = this.sheet().name.toLowerCase();
    return scanFormulaRefs(session.text, session.anchorSheet ?? this.sheet().name).map((ref) => ({
      ...ref, sameSheet: (ref.sheet ?? session.anchorSheet ?? this.sheet().name).toLowerCase() === active,
    }));
  }

  beginFormulaEdit(source: FormulaEditState["source"], text: string, cursor: number, mode: FormulaEditState["mode"]): void {
    if (this.isReadOnly()) return;
    if (this.formulaSession && this.formulaSession.source === source) {
      this.formulaSession = { ...this.formulaSession, text, cursor };
      this.render();
      return;
    }
    this.clipboard.clear();
    this.formulaSession = {
      source,
      mode,
      anchorRi: this.selection.ri,
      anchorCi: this.selection.ci,
      anchorSheet: this.sheet().name,
      text,
      cursor,
      activeStart: undefined,
    };
    this.render();
    this.emitUi();
  }

  updateFormulaEdit(text: string, cursor: number): void {
    const session = this.formulaSession;
    const formula = isFormulaText(text);
    if (!session) {
      if (formula) {
        this.beginFormulaEdit(this.editing ? "cell" : "bar", text, cursor, canInsertFormulaReference(text, cursor) ? "point" : "edit");
      }
      return;
    }
    if (session.text === text && session.cursor === cursor) return;
    if (!formula && session.anchorSheet === this.sheet().name) {
      this.formulaSession = null;
    } else {
      const canPoint = formula && canInsertFormulaReference(text, cursor);
      this.formulaSession = {
        ...session, text, cursor, activeStart: undefined,
        mode: text === session.text ? session.mode : canPoint ? "point" : "edit",
      };
    }
    this.render();
    this.emitUi();
  }

  toggleFormulaMode(): void {
    if (!this.formulaSession) {
      return;
    }
    this.formulaSession = {
      ...this.formulaSession,
      mode: this.formulaSession.mode === "point" ? "edit" : "point",
    };
    this.emitUi();
  }

  applyFormulaPoint(sri: number, sci: number, eri: number, eci: number): void {
    const session = this.formulaSession;
    if (!session || !isFormulaText(session.text)) return;
    const next = applyPointRef(session, new CellRange(sri, sci, eri, eci), this.sheet().name);
    if (next !== session) this.applyFormulaDraft(next);
  }

  nudgeFormulaPoint(dri: number, dci: number, extend: boolean): boolean {
    const session = this.formulaSession;
    if (!session || session.mode !== "point") {
      return false;
    }
    const current = refAtCursor(scanFormulaRefs(session.text, session.anchorSheet ?? this.sheet().name, false),
      session.cursor, session.activeStart);
    const sameSheet = (current?.sheet ?? session.anchorSheet) === this.sheet().name;
    const base = (sameSheet ? current?.range : undefined) ?? CellRange.cell(this.selection.ri, this.selection.ci);
    const next = applyPointRef(session, nudgeFormulaRange(base, dri, dci, extend), this.sheet().name);
    if (next === session) return false;
    this.applyFormulaDraft(next);
    return true;
  }

  lockFormulaReference(cursor: number): boolean {
    if (!this.formulaSession) return false;
    const next = cycleFormulaReference({ ...this.formulaSession, cursor });
    if (!next) return false;
    this.applyFormulaDraft(next);
    return true;
  }

  rewriteFormulaSpan(index: number, range: CellRange): void {
    const session = this.formulaSession;
    if (!session) {
      return;
    }
    const ref = this.formulaPaintRefs()[index];
    if (!ref) {
      return;
    }
    const next = rewriteFormulaRef(session.text, ref, range);
    this.applyFormulaDraft({ ...session, text: next.text, cursor: next.cursor, activeStart: ref.start, mode: "point" });
  }

  private applyFormulaDraft(next: FormulaEditState): void {
    this.formulaSession = next;
    this.writeFormulaSession();
    this.render();
    this.emitUi();
  }

  endFormulaEdit(restoreAnchor = false): void {
    const session = this.formulaSession;
    this.formulaSession = null;
    this.formulaAssist.hide();
    const origin = session?.anchorSheet && this.workbook.sheetNamed(session.anchorSheet);
    if (restoreAnchor && session && origin && origin !== this.sheet()) {
      this.rememberSheetView(true);
      this.workbook.setActive(this.workbook.sheets.indexOf(origin));
      this.restoreSheetView(true);
      this.selection.set(session.anchorRi, session.anchorCi, origin);
      this.ensureVisible();
    }
    this.render();
  }

  private writeFormulaSession(): void {
    const session = this.formulaSession;
    if (!session) {
      return;
    }
    if (session.source === "bar" || !this.editing) {
      this.formulaBarApply?.(session.text, session.cursor);
    }
    if (this.editing) {
      this.editor.value = session.text;
      this.editor.setSelectionRange(session.cursor, session.cursor);
      this.placeEditor();
      this.formulaAssist.refresh(this.editor);
    }
  }

  focusGrid(): void {
    this.scheduleCaptureFocus(true);
  }

  focusCapture(): void {
    this.scheduleCaptureFocus(false);
  }

  cancelCaptureFocus(): void {
    window.clearTimeout(this.focusTimer);
  }

  private isChromeFocused(): boolean {
    const active = document.activeElement;
    return (
      active instanceof HTMLElement
      && !!active.closest(".ho-sheet-formulabar, .ho-sheet-fx-input, .ho-sheet-addr, .ho-sheet-ribbon, .ho-sheet-browse-exit, .ho-sheet-tabs, .ho-sheet-statusbar, .ho-sheet-contextmenu, .ho-sheet-sort-filter, .ho-sheet-note-editor, .ho-sheet-comments-pane, .ho-sheet-find, .ho-sheet-print, dialog, .ho-sheet-chart-card, .ant-modal")
    );
  }

  private scheduleCaptureFocus(force: boolean): void {
    if (this.editing) {
      return;
    }
    if (!force && this.isChromeFocused()) {
      return;
    }
    this.placeCapture();
    window.clearTimeout(this.focusTimer);
    this.focusTimer = window.setTimeout(() => {
      if (this.editing || this.isChromeFocused()) {
        return;
      }
      this.capture.focus({ preventScroll: true });
    }, 20);
  }

  sheet(): Sheet {
    return this.workbook.active();
  }

  engine(): FormulaEngine {
    return this.engineInst;
  }

  setCaptionMeta(items: Array<{ label: string; value: string }>): void {
    this.captionMeta = items;
    this.emitUi();
  }

  afterChange(): void {
    this.refreshChangedWorkbook();
  }

  private refreshChangedWorkbook(originalXls?: File, viewOnly = false): void {
    this.chartDataRevision += 1;
    this.syncSizer();
    this.render();
    this.printUi.refresh();
    this.emitUi();
    this.emitChange(originalXls, viewOnly);
    this.focusCapture();
  }

  onUi(listener: () => void): void {
    this.uiListeners.push(listener);
  }

  onChange(listener: (viewOnly: boolean) => void): void {
    this.changeListeners.push(listener);
  }

  emitUi(): void {
    for (const listener of this.uiListeners) {
      listener();
    }
  }

  refreshLocale(): void {
    this.chartDataRevision += 1;
    this.findUi.refreshLocale();
    this.printUi.refresh();
    this.render();
    this.emitUi();
  }

  emitChange(originalXls?: File, viewOnly = false): void {
    this.originalXls = originalXls;
    for (const listener of this.changeListeners) {
      listener(viewOnly);
    }
  }

  ownsInteraction(target: EventTarget | null): boolean {
    return target instanceof Node &&
      (this.editorHost.contains(target) || (this.overlayHost !== document.body && this.overlayHost.contains(target)));
  }

  cancelOpen(): void {
    this.openingWorkbook?.abort();
  }

  destroy(): void {
    this.cancelOpen();
    this.pointer.cancelGesture();
    this.vbar.destroy();
    this.hbar.destroy();
    this.cancelResize();
    this.clearBorderTool(false);
    this.stopImageReady();
    this.formulaAssist.hide();
    this.menu.destroy();
    this.printUi.destroy();
    this.filterMenu.destroy();
    this.findUi.destroy();
    this.input.detach();
    this.cellSelect.destroy();
    this.chartEditor.close();
    this.chartLayer.destroy();
    this.noteEditor.destroy();
    this.noteTip.destroy();
    this.noteLayer.destroy();
    this.menu.hide();
    this.scroll.removeEventListener("scroll", this.onScroll);
    window.removeEventListener("resize", this.onResize);
    this.resizeObserver.disconnect();
    window.clearTimeout(this.focusTimer);
    this.uiListeners.length = 0;
    this.changeListeners.length = 0;
    this.root.replaceChildren();
  }

  isFillLocked(): boolean {
    return this.workbook.enforceEditLock && !this.templateMode;
  }

  isBrowsing(): boolean {
    return this.browseMode;
  }

  isReadOnly(): boolean {
    return this.browseMode || this.readOnlyMode || this.openedReadOnly || this.workbook.writeReserved;
  }

  setBrowseMode(on: boolean): void {
    if (on === this.browseMode) return;
    if (on && !this.isReadOnly()) this.finishEditingForReadOnly();
    this.browseMode = on;
    this.refreshReadOnlyMode();
  }

  // Host policy persists across files, even when the current file is already locked.
  setReadOnly(on: boolean): void {
    if (this.readOnlyMode === on && (on || !this.openedReadOnly)) return;
    if (on && !this.isReadOnly()) this.finishEditingForReadOnly();
    this.readOnlyMode = on;
    if (!on) this.openedReadOnly = false;
    this.refreshReadOnlyMode();
  }

  toggleWorkbookReadOnly(): void {
    if (this.readOnlyMode || this.workbook.writeReserved || this.browseMode) return;
    if (!this.openedReadOnly) this.finishEditingForReadOnly();
    this.openedReadOnly = !this.openedReadOnly;
    this.refreshReadOnlyMode();
  }

  private finishEditingForReadOnly(): void {
    this.commitFormulaBar();
    this.commitEdit("none");
    this.pointer.cancelGesture();
    this.clearBorderTool(false);
    this.cancelResize();
    this.cancelPaintFormat(false);
    this.chartLayer.cancelDrag();
    this.chartEditor.close();
    this.menu.hide();
    this.filterMenu.hide();
    this.cellSelect.hide();
    this.noteEditor.hide();
  }

  private refreshReadOnlyMode(): void {
    this.printUi.close();
    if (!this.isReadOnly()) this.previewZooms = new WeakMap();
    this.syncReadOnly();
    this.syncSizer();
    this.render();
    this.emitUi();
  }

  private syncReadOnly(): void {
    this.capture.readOnly = this.isReadOnly();
    this.findUi.syncReadOnly();
  }

  toggleReadOnlyRecommendation(): void {
    if (this.isReadOnly()) return;
    if (this.workbook.readOnlyRecommended) delete this.workbook.fileSharing.readOnlyRecommended;
    else this.workbook.fileSharing.readOnlyRecommended = "1";
    this.afterChange();
  }

  editControlEnabled(): boolean {
    return this.templateMode && this.workbook.keepEditables;
  }

  setEditControlEnabled(on: boolean): void {
    if (this.isReadOnly() || !this.templateMode || this.workbook.keepEditables === on) {
      return;
    }
    this.workbook.keepEditables = on;
    this.afterChange();
  }

  canEditCell(ri = this.selection.ri, ci = this.selection.ci): boolean {
    return this.canEditCellOnSheet(this.sheet(), ri, ci);
  }

  canEditCellOnSheet(sheet: Sheet, ri: number, ci: number): boolean {
    return !this.isReadOnly() && !sheet.isCellLocked(ri, ci) && !sheet.spills.get(ri, ci)
      && (!this.isFillLocked() || sheet.hasEditable(ri, ci));
  }

  canEditRange(range = this.selection.range): boolean {
    const sheet = this.sheet();
    if (this.isReadOnly() || sheet.spills.blocks(range)) return false;
    const fillLocked = this.isFillLocked();
    if (!fillLocked && !sheet.protected) return true;
    for (let ri = range.sri; ri <= range.eri; ri += 1) {
      for (let ci = range.sci; ci <= range.eci; ci += 1) {
        if (sheet.isCellLocked(ri, ci) || (fillLocked && !sheet.hasEditable(ri, ci))) {
          return false;
        }
      }
    }
    return true;
  }

  canEditSelection(): boolean {
    return this.selection.ranges().every((range) => this.canEditRange(range));
  }

  canMutateStructure(): boolean {
    return !this.isReadOnly() && !this.isFillLocked() && !this.sheet().protected;
  }

  canChangeSheetTabs(): boolean {
    return !this.isReadOnly() && !this.isFillLocked() && !this.workbook.structureProtected;
  }

  setWorkbookStructureProtection(enabled: boolean): void {
    if (this.isReadOnly() || this.isFillLocked()) return;
    this.formulaBarCommit?.();
    this.commitEdit("none");
    if (this.workbook.setStructureProtection(enabled)) this.afterChange();
  }

  toggleSheetProtection(): void {
    const sheet = this.sheet();
    if (this.isReadOnly() || this.isFillLocked() || sheet.protection.password || sheet.protection.hashValue) return;
    this.commitFormulaBar();
    this.commitEdit("none");
    this.pointer.cancelGesture();
    this.clearBorderTool(false);
    this.cancelResize();
    this.cancelPaintFormat(false);
    this.chartLayer.cancelDrag();
    this.filterMenu.hide();
    this.noteEditor.hide();
    const before = sheet.protection;
    const after = sheet.protected ? {} : { sheet: "1", objects: "1", scenarios: "1" };
    const apply = (options: typeof before) => {
      sheet.protection = options;
      this.afterChange();
    };
    this.history.do({ do: () => apply(after), undo: () => apply(before) });
  }

  private rejectLocked(kind: "cell" | "range" | "structure" = "cell"): boolean {
    const allowed = kind === "structure"
      ? this.canMutateStructure()
      : kind === "range"
        ? this.canEditSelection()
        : this.canEditCell();
    if (allowed) {
      return false;
    }
    this.onLockedEdit?.();
    return true;
  }

  newBlank(): void {
    this.openingWorkbook?.abort();
    this.formulaBarCancel?.();
    this.cancelResize();
    this.clearBorderTool(false);
    this.menu.hide();
    this.printUi.close();
    this.chartEditor.close();
    this.filterMenu.hide();
    this.cellSelect.hide();
    this.noteEditor.hide();
    this.noteTip.hide();
    this.workbook = Workbook.blank();
    this.openedReadOnly = false;
    this.previewZooms = new WeakMap();
    this.syncReadOnly();
    this.sheetViews = new WeakMap();
    this.engineInst.attach(this.workbook);
    this.history.clear();
    this.selection.set(0, 0);
    this.selectedImageId = undefined;
    this.clipboard.clear();
    this.cancelPaintFormat(false);
    this.workbookCaption = undefined;
    this.workbookSaveFormat = "xlsx";
    this.cancelEdit();
    this.scroll.scrollLeft = 0;
    this.scroll.scrollTop = 0;
    this.afterChange();
  }

  loadJson(json: unknown, caption?: string): void {
    this.replaceWorkbook(this.reader.read(json), caption);
  }

  async loadXlsx(input: Blob | ArrayBuffer, caption?: string): Promise<void> {
    await this.loadWorkbook(caption, async (signal) => {
      const { loadXlsxWorkbook } = await import("../../io/xlsx/loadXlsxWorkbook");
      return loadXlsxWorkbook(input, signal, this.onImportProgress);
    });
  }

  private async loadWorkbook(
    caption: string | undefined,
    read: (signal: AbortSignal) => Promise<Workbook>,
    { valuesReady = true, saveFormat = "xlsx", originalXls }: { valuesReady?: boolean; saveFormat?: WorkbookFormat; originalXls?: File } = {},
  ): Promise<void> {
    this.openingWorkbook?.abort();
    const opening = new AbortController();
    this.openingWorkbook = opening;
    let book: Workbook;
    try {
      book = await read(opening.signal);
      opening.signal.throwIfAborted();
    } finally {
      if (this.openingWorkbook === opening) this.openingWorkbook = undefined;
    }
    // Recheck after parsing so a failed load never discards the current document,
    // and edits made while the worker was running are protected as well.
    if (this.confirmFileReplace?.() === false) throw new DOMException("Open cancelled", "AbortError");
    this.replaceWorkbook(book, caption, valuesReady, saveFormat, originalXls);
  }

  async applyTemplate(buffer: ArrayBuffer): Promise<{
    appliedSheets: number;
    markCount: number;
    enabled: boolean;
    clearedLock: boolean;
  }> {
    if (this.isReadOnly()) throw new Error(t("当前处于只读模式。"));
    const { XlsxReader } = await import("../../io/xlsx/XlsxReader");
    const { applyTemplateToWorkbook } = await import("../../io/xlsx/templateLock");
    const template = await new XlsxReader().read(buffer);
    if (this.isReadOnly()) throw new Error(t("当前处于只读模式。"));
    const result = applyTemplateToWorkbook(this.workbook, template);
    this.replaceWorkbook(this.workbook, this.caption, false, this.saveFormat);
    return result;
  }

  async loadFile(file: File): Promise<void> {
    const name = file.name.toLowerCase();
    if (name.endsWith(".xlsx")) {
      await this.loadXlsx(file, file.name);
      return;
    }
    if (name.endsWith(".csv")) {
      await this.loadWorkbook(file.name, async (signal) => {
        const { loadCsvWorkbook } = await import("../../io/csv/loadCsvWorkbook");
        return loadCsvWorkbook(file, signal, this.onImportProgress);
      }, { saveFormat: "csv" });
      return;
    }
    if (name.endsWith(".xls")) {
      await this.loadWorkbook(file.name, async (signal) => {
        const { loadXlsWorkbook } = await import("../../io/xls/loadXlsWorkbook");
        return loadXlsWorkbook(file, signal, this.onImportProgress);
      }, { saveFormat: "xls", originalXls: file });
      return;
    }
    await this.loadWorkbook(file.name, async (signal) => {
      const text = await file.text();
      signal.throwIfAborted();
      return this.reader.read(JSON.parse(text) as unknown);
    }, { valuesReady: false });
  }

  private replaceWorkbook(
    book: Workbook, caption: string | undefined, valuesReady = false, saveFormat: WorkbookFormat = "xlsx", originalXls?: File,
  ): void {
    this.openingWorkbook?.abort();
    this.formulaBarCancel?.();
    this.printUi.close();
    this.chartEditor.close();
    this.cancelResize();
    this.clearBorderTool(false);
    this.menu.hide();
    if (this.workbook !== book) this.openedReadOnly = book.readOnlyRecommended;
    this.workbook = book;
    this.workbook.ensureVisibleActiveSheet();
    this.previewZooms = new WeakMap();
    this.syncReadOnly();
    this.sheetViews = new WeakMap();
    if (this.templateMode) {
      book.enforceEditLock = false;
    }
    this.engineInst.attach(book, valuesReady);
    if (!valuesReady) {
      this.engineInst.recalculate(book.active());
      for (const sheet of book.sheets) sheet.refreshFilterView();
    }
    this.history.clear();
    const active = this.sheet();
    this.selection.set(active.visibleDimension("row", 0, 1) ?? 0, active.visibleDimension("column", 0, 1) ?? 0, active);
    this.selectedImageId = undefined;
    this.clipboard.clear();
    this.cancelPaintFormat(false);
    this.cellSelect.hide();
    this.noteEditor.hide();
    this.noteTip.hide();
    this.workbookCaption = caption;
    this.workbookSaveFormat = saveFormat;
    this.cellBadges.clearAll();
    this.cancelEdit();
    this.scroll.scrollLeft = 0;
    this.scroll.scrollTop = 0;
    this.refreshChangedWorkbook(originalXls);
  }

  exportJson(): WorkbookJson {
    return this.writer.write(this.workbook);
  }

  exportCsv(): Blob {
    return writeCsvSheet(this.sheet());
  }

  async exportXls(warn?: (warnings: string[]) => void): Promise<Blob | ArrayBuffer> {
    // Preserve opaque streams and legacy objects until the first workbook change.
    if (this.originalXls) return this.originalXls;
    const book = this.workbook;
    const { writeXlsWorkbook } = await import("../../io/xls/XlsWriter");
    return writeXlsWorkbook(book, warn);
  }

  async exportXlsx(persistedCheckmarksOnly = false): Promise<ArrayBuffer> {
    const book = this.workbook;
    const { XlsxWriter } = await import("../../io/xlsx/XlsxWriter");
    return new XlsxWriter().write(book, persistedCheckmarksOnly);
  }

  commitCheckmarks(): void {
    if (this.isReadOnly()) return;
    for (const sheet of this.workbook.sheets) {
      sheet.commitSessionCheckmarks();
    }
  }

  private readonly validationTip = document.createElement("aside");

  private renderValidationTip(): void {
    const tip = this.validationTip;
    const { ri, ci } = this.selection;
    const attrs = validationAt(this.sheet().dataValidations, ri, ci)?.attributes;
    if (!attrs || !["true", "1"].includes(attrs.showInputMessage) || (!attrs.prompt && !attrs.promptTitle)
      || this.isReadOnly() || this.isFormulaEditing() || this.selectedImageId !== undefined) {
      tip.remove();
      return;
    }
    const rect = this.cellScreenRect();
    const zoom = this.zoomFactor();
    const x = rect.x * zoom, y = rect.y * zoom, bottom = y + rect.height * zoom;
    const width = this.root.clientWidth, height = this.root.clientHeight;
    if (bottom <= 0 || x + rect.width * zoom <= 0 || x >= width || y >= height) {
      tip.remove();
      return;
    }
    if (!tip.parentElement) {
      tip.className = "ho-sheet-validation-tip";
      tip.setAttribute("role", "status");
      tip.replaceChildren(document.createElement("strong"), document.createElement("span"));
      this.root.append(tip);
    }
    const title = tip.firstElementChild!, body = tip.lastElementChild!;
    if (title.textContent !== (attrs.promptTitle ?? "")) title.textContent = attrs.promptTitle ?? "";
    if (body.textContent !== (attrs.prompt ?? "")) body.textContent = attrs.prompt ?? "";
    tip.style.left = Math.max(4, Math.min(x, width - tip.offsetWidth - 16)) + "px";
    tip.style.top = Math.max(4, bottom + tip.offsetHeight + 22 <= height ? bottom + 5 : y - tip.offsetHeight - 5) + "px";
  }

  render(): void {
    const sheet = this.sheet();
    this.applyViewportZoom();
    const zoom = this.zoomFactor();
    const width = Math.max(1, this.scroll.clientWidth);
    const height = Math.max(1, this.scroll.clientHeight);
    this.draw.resize(width, height, zoom);
    this.painter.paint(
      this.draw,
      sheet,
      this.selection,
      this.scroll.scrollLeft,
      this.scroll.scrollTop,
      this.selectedImageId,
      this.clipboardRange() ?? this.paintFormatRange(),
      this.formulaPaintRefs(),
      this.fillPreview,
      !this.isReadOnly() && !sheet.protected && !this.editing && !this.isFormulaEditing() && !this.borderTool && this.selectedImageId === undefined,
      this.editControlEnabled() || this.workbook.enforceEditLock,
    );
    this.chartLayer.render(this.sheet(), this.scrollX(), this.scrollY(), this.chartDataRevision, this.isFormulaEditing(), zoom);
    const noteOrigin = this.noteCell();
    this.noteLayer.render(sheet, this.chartDataRevision, this.scroll, noteOrigin.ri, noteOrigin.ci);
    this.renderValidationTip();
    this.placeEditor();
    this.placeNoteEditor();
    this.placeCapture();
    this.vbar.layout();
    this.hbar.layout();
  }

  setFormulaBarVisible(show: boolean): void {
    if (!show) this.formulaBarCommit?.();
    this.formulaBarVisible = show;
    this.emitUi();
  }

  zoomToSelection(): void {
    const sheet = this.sheet();
    const range = this.selection.ranges().reduce((bounds, item) => bounds.union(item));
    const left = sheet.colLeft(range.sci);
    const width = sheet.colLeft(range.eci + 1) - left;
    let top = Infinity;
    let bottom = 0;
    let offset = 0;
    for (const ri of sheet.eachViewRow()) {
      const next = offset + sheet.rows.getHeight(ri);
      if (ri >= range.sri && ri <= range.eri) {
        top = Math.min(top, offset);
        bottom = next;
      }
      offset = next;
    }
    if (!Number.isFinite(top)) return;
    const frozenWidth = sheet.freezeTotalWidth();
    const frozenHeight = sheet.freezeTotalHeight();
    const headerWidth = sheet.pageLayout.showHeadings ? INDEX_WIDTH : 0;
    const headerHeight = sheet.pageLayout.showHeadings ? HEADER_HEIGHT : 0;
    const viewportWidth = this.root.clientWidth - SCROLLBAR_SIZE;
    const viewportHeight = this.root.clientHeight - SCROLLBAR_SIZE;
    this.setSheetZoom(Math.floor(DEFAULT_SHEET_ZOOM * Math.min(
      viewportWidth / (width + headerWidth + Math.min(left, frozenWidth) + 1),
      viewportHeight / (bottom - top + headerHeight + Math.min(top, frozenHeight) + 1),
    )));
    this.scroll.scrollLeft = Math.max(0, left - frozenWidth);
    this.scroll.scrollTop = Math.max(0, top - frozenHeight);
    this.render();
  }

  zoomFactor(): number {
    return this.sheetZoom() / DEFAULT_SHEET_ZOOM;
  }

  sheetZoom(): number {
    const sheet = this.sheet();
    return this.previewZooms.get(sheet) ?? sheet.viewZoom;
  }

  setSheetZoom(percent: number): void {
    const sheet = this.sheet();
    const next = normalizeSheetZoom(percent);
    if (next === this.sheetZoom()) return;
    const { scrollLeft, scrollTop } = this.scroll;
    if (this.isReadOnly()) this.previewZooms.set(sheet, next);
    else sheet.viewZoom = next;
    this.applyViewportZoom();
    this.scroll.scrollLeft = scrollLeft;
    this.scroll.scrollTop = scrollTop;
    this.filterMenu.hide();
    this.cellSelect.hide();
    this.noteTip.hide();
    this.render();
    this.emitUi();
    if (!this.isReadOnly()) this.emitChange();
  }

  private applyViewportZoom(): void {
    const zoom = String(this.zoomFactor());
    if (this.grid.style.zoom !== zoom) this.grid.style.zoom = zoom;
    this.root.classList.toggle("is-headingless", !this.sheet().pageLayout.showHeadings);
  }

  pointerInGrid(clientX: number, clientY: number): { x: number; y: number } {
    const rect = this.scroll.getBoundingClientRect();
    const zoom = this.zoomFactor();
    return { x: (clientX - rect.left) / zoom, y: (clientY - rect.top) / zoom };
  }

  scrollX(): number {
    return this.scroll.scrollLeft;
  }

  scrollY(): number {
    return this.scroll.scrollTop;
  }

  acceptsInput(entries: IncomingCell[]): boolean {
    const invalid = invalidEntry(this.workbook, this.sheet(), entries);
    if (!invalid) return true;
    const attrs = validationAt(this.sheet().dataValidations, invalid.ri, invalid.ci)!.attributes;
    const address = xy2expr(invalid.ci, invalid.ri);
    const advisory = attrs.errorStyle === "warning" || attrs.errorStyle === "information";
    const reason = advisory ? t("单元格 {0} 的值不符合数据验证规则。", address)
      : t("单元格 {0} 的值不符合数据验证规则，未应用本次更改。", address);
    const message = [attrs.errorTitle, reason, attrs.error].filter(Boolean).join("\n");
    if (advisory) {
      const label = attrs.errorStyle === "warning" ? t("警告") : t("信息");
      return window.confirm([label, message, t("仍要应用本次更改吗？")].join("\n"));
    }
    window.alert(message);
    return false;
  }

  enterSelection(text: string): boolean {
    const sheet = this.sheet();
    const ranges = this.selection.ranges();
    if (ranges.length === 1 && !ranges[0].multiple()) return this.setCellText(text);
    if (ranges.some(range => sheet.merges.intersects(range))) {
      window.alert(t("请先取消所选区域中的合并单元格。"));
      return false;
    }
    if (!this.canEditSelection()) {
      this.onLockedEdit?.();
      return false;
    }
    const { ri: originRow, ci: originCol } = this.selection;
    const entries: IncomingCell[] = [];
    const seen = ranges.length > 1 ? new Set<number>() : undefined;
    for (const range of ranges) {
      range.each((ri, ci) => {
        if (sheet.autoFilter.hiddenRows.has(ri)) return;
        const key = ri * 16384 + ci;
        if (seen?.has(key)) return;
        seen?.add(key);
        const literal = isTextFormat(sheet.getCellStyle(ri, ci).numFmt);
        entries.push({ ri, ci, text: literal ? text : translateFormula(text, ri - originRow, ci - originCol, sheet.name) });
      });
    }
    if (!entries.length || !this.acceptsInput(entries)) return false;
    this.history.do(new ReplaceCellsCommand(this, entries));
    return true;
  }

  setCellText(text: string): boolean {
    if (this.rejectLocked()) {
      return false;
    }
    const { ri, ci } = this.selection;
    const cell = this.sheet().getCell(ri, ci);
    const current = cell?.text ?? "";
    const fmt = this.sheet().getCellStyle(ri, ci).numFmt;
    const alreadyApplied = current === text && (typeof cell?.value === "number" || !/^general$/i.test(fmt?.trim() || "General"));
    if (alreadyApplied) {
      this.afterChange();
      return true;
    }
    if (!this.acceptsInput([{ ri, ci, text }])) {
      this.emitUi();
      return false;
    }
    this.history.do(new SetCellTextCommand(this, ri, ci, text));
    return true;
  }

  enterEdit(initial?: string): void {
    if (this.rejectLocked()) {
      return;
    }
    const control = this.sheet().getCellControl(this.selection.ri, this.selection.ci);
    if (control?.kind === "switch") {
      this.toggleSwitchCell();
      return;
    }
    if (control?.kind === "dropdown") {
      this.openCellDropdown();
      return;
    }
    this.clipboard.clear();
    const cell = this.sheet().getCell(this.selection.ri, this.selection.ci);
    this.editing = true;
    this.capture.value = "";
    this.capture.classList.remove("is-ime");
    this.root.classList.add("is-editing");
    const style = this.sheet().getCellStyle(this.selection.ri, this.selection.ci);
    this.initialEditText = cellEditText(cell, style);
    this.editor.value = initial ?? this.initialEditText;
    this.editor.classList.add("is-on");
    this.placeEditor();
    this.editor.focus();
    const formula = isFormulaText(this.editor.value);
    if (initial !== undefined || formula) {
      this.editor.setSelectionRange(this.editor.value.length, this.editor.value.length);
    } else {
      this.editor.select();
    }
    if (formula) {
      const mode = initial !== undefined && canInsertFormulaReference(initial, this.editor.selectionStart) ? "point" : "edit";
      this.beginFormulaEdit("cell", this.editor.value, this.editor.selectionStart, mode);
    } else {
      this.render();
    }
    this.emitUi();
  }

  commitEdit(move: "down" | "up" | "right" | "left" | "none" | "selection" = "none"): boolean {
    if (!this.editing) {
      return true;
    }
    this.endFormulaEdit();
    const text = this.editor.value;
    this.editing = false;
    this.editor.classList.remove("is-on");
    this.root.classList.remove("is-editing");
    const applied = move === "selection" ? this.enterSelection(text) : text === this.initialEditText || this.setCellText(text);
    if (move === "down") {
      this.selection.move(1, 0, this.sheet());
    } else if (move === "up") {
      this.selection.move(-1, 0, this.sheet());
    } else if (move === "right") {
      this.selection.move(0, 1, this.sheet());
    } else if (move === "left") {
      this.selection.move(0, -1, this.sheet());
    }
    this.ensureVisible();
    this.render();
    this.emitUi();
    this.focusCapture();
    return applied;
  }

  cancelEdit(): void {
    this.endFormulaEdit();
    this.editing = false;
    this.editor.classList.remove("is-on");
    this.root.classList.remove("is-editing");
    this.editor.value = "";
    this.render();
    this.emitUi();
    this.focusCapture();
  }

  applyFormat(action: FormatAction): void {
    if (this.sheet().protected) return;
    if (this.rejectLocked("range")) {
      return;
    }
    const ranges = this.selection.ranges().map((range) => range.clone());
    if (action.type === "clear") {
      this.history.do(new SetCellStyleCommand(this, ranges, "clear"));
      return;
    }
    const current = this.sheet().getCellStyle(this.selection.ri, this.selection.ci);
    const patch = formatToPatch(action, current);
    this.history.do(new SetCellStyleCommand(this, ranges, patch));
  }

  applyCellStyle(style: CellStyle | "clear"): void {
    if (this.sheet().protected) return;
    if (this.rejectLocked("range")) return;
    this.history.do(new SetCellStyleCommand(this, this.selection.ranges().map((range) => range.clone()), style));
  }

  requestRenameActiveSheet(): void {
    this.onRequestRenameSheet?.(this.workbook.activeIndex, this.sheet().name);
  }

  applyBorder(mode: BorderMode, color = this.borderColor): void {
    const ranges = this.selection.ranges();
    if (!this.canFormatBorders(ranges)) return;
    this.clearBorderTool(false);
    this.lastBorder = mode;
    this.history.do(this.borderCommand(ranges, mode, color));
  }

  setBorderLine(line: BorderLine): void {
    if (this.isReadOnly() || this.sheet().protected) return;
    this.borderLine = line;
    this.emitUi();
  }

  setBorderColor(color: string): void {
    if (this.isReadOnly() || this.sheet().protected || !/^#[0-9a-f]{6}$/i.test(color)) return;
    this.borderColor = color.toLowerCase();
    this.emitUi();
  }

  setBorderTool(tool: BorderTool): void {
    const wasActive = this.borderTool === tool;
    if (this.isReadOnly() || this.sheet().protected) return;
    this.clearBorderTool(false);
    if (!wasActive) {
      this.commitFormulaBar();
      this.commitEdit("none");
      this.cancelPaintFormat(false);
      this.selectImage(undefined);
      this.borderTool = tool;
      this.scroll.style.cursor = "crosshair";
    }
    this.focusGrid();
    this.render();
    this.emitUi();
  }

  clearBorderTool(refresh = true): boolean {
    if (!this.borderTool) return false;
    this.borderTool = undefined;
    this.pointer.cancelGesture();
    this.scroll.style.cursor = "";
    if (refresh) {
      this.render();
      this.emitUi();
    }
    return true;
  }

  applyDrawnBorder(range: CellRange, pattern: BorderMode | BorderPattern): void {
    if (!this.borderTool || !this.canFormatBorders([range])) {
      this.render();
      return;
    }
    this.history.do(this.borderCommand([range], pattern));
  }

  applyBorderFormat(style: CellStyle, pattern: BorderPattern): void {
    const ranges = this.selection.ranges();
    if (!this.canFormatBorders(ranges)) return;
    const hasStyle = !!Object.keys(style).length;
    if (!Object.keys(pattern).length) {
      if (hasStyle) this.applyCellStyle(style);
      return;
    }
    const borders = this.borderCommand(ranges, pattern);
    const format = hasStyle ? new SetCellStyleCommand(this, ranges, style) : undefined;
    this.history.do(format ? {
      do: () => { format.do(); borders.do(); },
      undo: () => { borders.undo(); format.undo(); },
    } : borders);
  }

  private canFormatBorders(ranges: CellRange[]): boolean {
    return !this.sheet().protected && ranges.every((range) => this.canEditRange(expandBorderRange(this.sheet(), range)));
  }

  private borderCommand(ranges: CellRange[], mode: BorderMode | BorderPattern, color = this.borderColor): ApplyBorderCommand {
    const sheet = this.sheet();
    return new ApplyBorderCommand(this, ranges, mode, color, this.borderLine, (ri, ci) => this.canEditCellOnSheet(sheet, ri, ci));
  }

  borderStroke(): [BorderLine, string] {
    return [this.borderLine, this.borderColor];
  }

  mergeSelection(mode: "normal" | "center" | "across" = "normal"): void {
    if (this.rejectLocked("structure")) {
      return;
    }
    const range = this.selection.range;
    if (!range.multiple() || (mode === "across" && range.colCount() === 1)) {
      return;
    }
    if (this.sheet().styledTables.some((table) => CellRange.valueOf(table.ref).intersects(range))) {
      window.alert(t("请在表格范围外合并单元格。"));
      return;
    }
    const merges = this.sheet().merges.snapshot().filter((merge) => merge.intersects(range));
    if (merges.some((merge) => !range.contains(merge) || (mode === "across" && merge.rowCount() > 1))) {
      window.alert(t("请先取消选区内已有的合并。"));
      return;
    }
    this.history.do(new MergeCommand(this, range, mode));
  }

  toggleAutoFilter(): void {
    if (!this.canMutateStructure()) return;
    this.filterMenu.hide();
    this.history.do(new ToggleAutoFilterCommand(this, this.selection.range.clone()));
  }

  printPreview(): void {
    this.commitFormulaBar();
    this.commitEdit("none");
    if (this.printUi.isOpen()) {
      this.printUi.print();
      return;
    }
    const sheet = this.sheet();
    this.printUi.open(sheet, this.isReadOnly() ? undefined : (patch) => {
      if (this.sheet() === sheet) this.applyPageLayout(patch);
    });
  }

  applyPageLayout(patch: PageLayoutPatch): void {
    if (this.isReadOnly()) return;
    this.commitFormulaBar();
    this.commitEdit("none");
    const sheet = this.sheet();
    const before = sheet.pageLayout;
    const next = readPageLayout({ ...before, ...patch });
    if (before.background === next.background &&
      JSON.stringify({ ...before, background: undefined }) === JSON.stringify({ ...next, background: undefined })) {
      this.printUi.refresh();
      return;
    }
    this.history.do({
      do: () => {
        sheet.pageLayout = next;
        this.afterChange();
      },
      undo: () => {
        sheet.pageLayout = before;
        this.afterChange();
      },
    });
  }

  pickPageBackground(): void {
    if (this.isReadOnly()) return;
    const sheet = this.sheet();
    const input = document.createElement("input");
    input.type = "file";
    input.accept = "image/png,image/jpeg,image/gif";
    input.addEventListener("change", async () => {
      const file = input.files?.[0];
      if (!file) return;
      try {
        const url = await readFileDataUrl(file);
        const { image } = await measureImage(url);
        if (this.sheet() !== sheet) return;
        imageCache.prime(url, image);
        this.applyPageLayout({ background: url });
      } catch {
        window.alert(t("无法读取背景图片。"));
      }
    }, { once: true });
    input.click();
  }

  openFind(tab: "find" | "replace" = "find"): void {
    this.commitEdit("none");
    this.findUi.open(tab);
  }

  findNext(backward = false): void {
    this.findUi.findNext(backward);
  }

  revealCell(sheetIndex: number, ri: number, ci: number): void {
    if (this.workbook.sheets[sheetIndex]?.visibility !== "visible") return;
    this.commitEdit("none");
    this.switchSheet(sheetIndex);
    this.selection.set(ri, ci, this.sheet());
    this.ensureVisible();
    this.render();
    this.emitUi();
  }

  insertFunction(name: string): void {
    if (this.rejectLocked()) {
      return;
    }
    const item = FORMULA_ITEMS.find((entry) => entry.name === name);
    if (!item) {
      return;
    }
    const text = formulaStub(name);
    const session = this.formulaSession;
    this.rememberFunction(name);
    if (session && isFormulaText(session.text)) {
      const insertion = text.slice(1);
      const next = session.text.slice(0, session.cursor) + insertion + session.text.slice(session.cursor);
      const cursor = session.cursor + insertion.indexOf("(") + 1;
      this.formulaSession = { ...session, text: next, cursor, activeStart: undefined };
      this.writeFormulaSession();
      if (session.source === "cell") this.editor.focus();
      this.render();
      this.emitUi();
      return;
    }
    this.formulaBarCommit?.();
    this.commitEdit("none");
    this.enterEdit(text);
    const cursor = text.indexOf("(") + 1;
    this.editor.setSelectionRange(cursor, cursor);
    this.updateFormulaEdit(text, cursor);
  }

  rememberFunction(name: string): void {
    const previous = this.recentFunctions.indexOf(name);
    if (previous >= 0) this.recentFunctions.splice(previous, 1);
    this.recentFunctions.unshift(name);
    if (this.recentFunctions.length > 8) this.recentFunctions.pop();
  }

  toggleShowFormulas(): void {
    if (this.isReadOnly() || this.sheet().protected) return;
    this.formulaBarCommit?.();
    this.commitEdit("none");
    this.sheet().showFormulas = !this.sheet().showFormulas;
    this.afterChange();
  }

  calculateFormulas(currentOnly: boolean): void {
    if (this.isReadOnly()) return;
    this.formulaBarCommit?.();
    this.commitEdit("none");
    if (currentOnly) this.engineInst.recalculateCurrentSheet(this.sheet());
    else this.engineInst.recalculate(this.sheet());
    for (const sheet of currentOnly ? [this.sheet()] : this.workbook.sheets) sheet.refreshFilterView();
    this.afterChange();
  }

  toggleFreeze(): void {
    if (this.sheet().freezeIsActive()) this.setFrozenPanes(0, 0);
    else if (this.selection.ri || this.selection.ci) this.setFrozenPanes(this.selection.ri, this.selection.ci);
    else {
      const sheet = this.sheet();
      const halfWidth = Math.max(0, this.scroll.clientWidth - INDEX_WIDTH) / 2;
      const halfHeight = Math.max(0, this.scroll.clientHeight - HEADER_HEIGHT) / 2;
      this.setFrozenPanes(sheet.findRowAt(halfHeight)?.ri ?? 0, sheet.findColAt(halfWidth)?.ci ?? 0);
    }
  }

  setFrozenPanes(rows: number, columns: number): void {
    if (this.sheet().protected) return;
    const [currentRows, currentColumns] = this.sheet().freeze;
    if (rows === currentRows && columns === currentColumns) return;
    this.history.do(new SetFreezeCommand(this, rows, columns));
  }

  openFilterMenu(ci: number): void {
    if (!this.canMutateStructure()) return;
    const sheet = this.sheet();
    if (!sheet.autoFilter.active()) {
      return;
    }
    const items = sheet.autoFilter.items(
      ci,
      (ri, col) => cellDisplay(sheet.getCell(ri, col), sheet.getCellStyle(ri, col)),
      (ri, col) => sheet.getCellVerdict(ri, col),
      (ri, col) => sheet.getCellMark(ri, col),
      (ri, col) => sheet.getCell(ri, col)?.value,
    );
    const filter = sheet.autoFilter.getFilter(ci);
    const sort = sheet.autoFilter.getSort(ci);
    this.filterMenu.set(ci, items, isCustomFilter(filter?.operator) ? undefined : filter?.value, sort?.order, !!filter);
    const box = sheet.filterHeaderBox(sheet.autoFilter.hrange().sri, ci);
    const screen = cellScreenXY(sheet, box.x, box.y, this.scroll.scrollLeft, this.scroll.scrollTop);
    const at = this.viewportPoint(screen.x, screen.y + box.height);
    this.filterMenu.show(
      at.x,
      at.y + 2,
    );
  }

  unmergeSelection(): void {
    if (this.rejectLocked("structure")) {
      return;
    }
    this.history.do(new UnmergeCommand(this, this.selection.range));
  }

  insertRow(): void {
    if (this.rejectLocked("structure")) {
      return;
    }
    this.history.do(new InsertRowCommand(this, this.selection.range.sri, this.selection.range.rowCount()));
  }

  onRequestAppendRows: (() => void) | null = null;
  onRequestRenameSheet: ((index: number, currentName: string) => void) | null = null;
  onLockedEdit: (() => void) | null = null;

  appendRowsBelow(count: number): void {
    if (this.rejectLocked("structure")) {
      return;
    }
    const n = Math.min(500, Math.max(1, Math.floor(Number(count) || 1)));
    const index = this.selection.range.eri + 1;
    this.history.do(new InsertRowCommand(this, index, n));
    this.selection.set(index, this.selection.ci, this.sheet());
    this.afterChange();
  }

  insertColumn(): void {
    if (this.rejectLocked("structure")) {
      return;
    }
    this.history.do(new InsertColumnCommand(this, this.selection.range.sci, this.selection.range.colCount()));
  }

  deleteRow(): void {
    if (this.rejectLocked("structure")) {
      return;
    }
    this.history.do(new DeleteRowCommand(this, this.selection.range.sri, this.selection.range.rowCount()));
    this.selection.set(Math.min(this.selection.ri, this.sheet().rows.len - 1), this.selection.ci, this.sheet());
    this.afterChange();
  }

  deleteColumn(): void {
    if (this.rejectLocked("structure")) {
      return;
    }
    this.history.do(new DeleteColumnCommand(this, this.selection.range.sci, this.selection.range.colCount()));
    this.selection.set(this.selection.ri, Math.min(this.selection.ci, this.sheet().cols.len - 1), this.sheet());
    this.afterChange();
  }

  beginResize(axis: DimensionAxis, index: number): boolean {
    if (this.rejectLocked("structure")) return false;
    this.cancelResize();
    const sheet = this.sheet();
    const selected = axis === "row" ? this.selection.coversRow(index) : this.selection.coversCol(index);
    const indexes = selected && this.selection.selectsWholeDimensions(axis, sheet)
      ? this.selection.dimensionIndexes(axis) : [index];
    this.resizeDrag = {
      sheet, axis, before: captureDimensionSizes(sheet, axis, indexes),
      initial: axis === "row" ? sheet.rows.getHeight(index) : sheet.cols.getWidth(index),
    };
    return true;
  }

  previewResize(delta: number): void {
    const drag = this.resizeDrag;
    if (!drag || drag.sheet !== this.sheet()) return;
    const size = Math.max(drag.axis === "row" ? MIN_ROW_HEIGHT : MIN_COL_WIDTH, Math.round(drag.initial + delta));
    if (size === (drag.size ?? drag.initial)) return;
    drag.size = size;
    setDimensionSizes(drag.sheet, drag.axis, new Map(Array.from(drag.before.keys(), (index) => [index, size])));
    this.syncSizer();
    this.render();
  }

  finishResize(): void {
    const drag = this.resizeDrag;
    if (!drag) return;
    this.resizeDrag = undefined;
    if (drag.size === undefined) return;
    setDimensionSizes(drag.sheet, drag.axis, drag.before);
    if (drag.sheet === this.sheet() && this.canMutateStructure() && drag.size !== drag.initial) {
      const after = new Map(Array.from(drag.before.keys(), (index) => [index, drag.size]));
      this.history.do(new ResizeCommand(this, drag.axis, drag.before, after));
    } else {
      this.syncSizer();
      this.render();
    }
  }

  cancelResize(): boolean {
    const drag = this.resizeDrag;
    if (!drag) return false;
    this.resizeDrag = undefined;
    if (drag.size !== undefined) {
      setDimensionSizes(drag.sheet, drag.axis, drag.before);
      if (drag.sheet === this.sheet()) {
        this.syncSizer();
        this.render();
      }
    }
    return true;
  }

  setDimensionsHidden(axis: DimensionAxis, hidden: boolean, all = false): void {
    if (this.rejectLocked("structure")) return;
    this.cancelResize();
    const sheet = this.sheet();
    const indexes = this.visibilityTargets(axis, hidden, all);
    if (!indexes.length) return;
    const dimensions = axis === "row" ? sheet.rows : sheet.cols;
    const apply = (hide: boolean) => {
      for (const index of indexes) dimensions.setHidden(index, hide);
      if (sheet === this.sheet()) {
        const { ri, ci } = this.selection;
        const active = axis === "row" ? ri : ci;
        if (dimensions.isHidden(active)) {
          const next = sheet.visibleDimension(axis, active, 1) ?? sheet.visibleDimension(axis, active, -1);
          if (next !== undefined) {
            this.selection.set(axis === "row" ? next : ri, axis === "column" ? next : ci, sheet);
            this.ensureVisible();
          }
        }
      }
      this.afterChange();
    };
    this.history.do({ do: () => apply(hidden), undo: () => apply(!hidden) });
  }

  private visibilityTargets(axis: DimensionAxis, hidden: boolean, all = false): number[] {
    const sheet = this.sheet();
    const dimensions = axis === "row" ? sheet.rows : sheet.cols;
    if (all) return [...dimensions.hiddenIndexes()];
    const selected = [...this.selection.dimensionIndexes(axis)];
    const affected = selected.filter((index) => index >= 0 && index < dimensions.len && dimensions.isHidden(index) !== hidden);
    if (hidden) {
      const visible = dimensions.len - [...dimensions.hiddenIndexes()].length;
      return affected.length < visible ? affected : [];
    }
    if (affected.length || selected.length !== 1) return affected;

    // A visible header directly after a hidden block can reveal that block.
    const anchor = selected[0];
    for (let index = anchor - 1; index >= 0 && dimensions.isHidden(index); index -= 1) affected.push(index);
    if (!affected.length && sheet.visibleDimension(axis, anchor + 1, 1) === undefined) {
      for (let index = anchor + 1; index < dimensions.len && dimensions.isHidden(index); index += 1) affected.push(index);
    }
    return affected;
  }

  showContextMenu(x: number, y: number, kind: ContextMenuKind = "cell", keyboard = false): void {
    this.cancelCaptureFocus();
    this.filterMenu.hide();
    this.cellSelect.hide();
    this.hideNoteTip();
    const sheet = this.sheet();
    const range = this.selection.range;
    const comment = this.commentSelection();
    const cell = sheet.getCell(comment.ri, comment.ci);
    const editable = this.canEditSelection();
    const structureEditable = this.canMutateStructure();
    const singleArea = this.selection.extras.length === 0;
    const filter = sheet.autoFilter;
    const filterRange = filter.range();
    const inFilter = !this.isReadOnly() && !sheet.protected && filter.active() && filterRange.includes(comment.ri, comment.ci);
    const merge = sheet.merges.getFirstIncludes(range.sri, range.sci);
    this.menu.show({
      kind, readOnly: this.isReadOnly(), sheetProtected: sheet.protected,
      editable, activeCellEditable: this.canEditCell(comment.ri, comment.ci), structureEditable,
      canFormat: !sheet.protected && editable, canCopy: singleArea, singleArea,
      canMerge: structureEditable && singleArea && range.multiple() && !merge?.equals(range),
      canUnmerge: structureEditable && singleArea && sheet.merges.intersects(range),
      internalCopy: this.clipboard.payload?.mode === "copy",
      deleteRows: range.rowCount() < sheet.rows.len,
      deleteColumns: range.colCount() < sheet.cols.len,
      hideRows: kind === "row" && structureEditable && this.visibilityTargets("row", true).length > 0,
      hideColumns: kind === "column" && structureEditable && this.visibilityTargets("column", true).length > 0,
      unhideRows: (kind === "row" || kind === "sheet") && structureEditable && this.visibilityTargets("row", false, kind === "sheet").length > 0,
      unhideColumns: (kind === "column" || kind === "sheet") && structureEditable && this.visibilityTargets("column", false, kind === "sheet").length > 0,
      hasComment: !!comment.thread, hasNote: !!cellNoteText(cell),
      hasLink: !!cell?.hyperlink && (cell.hyperlink.startsWith("#") || /^(?:https?:|mailto:|tel:)/i.test(cell.hyperlink)),
      noteShown: this.noteLayer.showing(sheet, comment.ri, comment.ci),
      templateControls: !this.isReadOnly() && !sheet.protected && this.templateMode && this.editControlEnabled(),
      canSort: singleArea && editable && structureEditable,
      hasFilter: inFilter, canFilterValue: inFilter && structureEditable && comment.ri > filterRange.sri,
      hasColumnFilter: inFilter && structureEditable && !!filter.getFilter(comment.ci)?.value.length,
      filterActive: filter.active(), frozen: sheet.freezeIsActive(),
    }, x, y, keyboard);
  }

  showKeyboardContextMenu(): void {
    const sheet = this.sheet();
    const range = this.selection.range;
    const wholeRows = range.sci === 0 && range.eci === sheet.cols.len - 1;
    const wholeColumns = range.sri === 0 && range.eri === sheet.rows.len - 1;
    const kind = this.selectedImageId !== undefined ? "image" :
      wholeRows && wholeColumns ? "sheet" : wholeRows ? "row" : wholeColumns ? "column" : "cell";
    const box = this.cellScreenRect();
    const at = this.viewportPoint(box.x, box.y + box.height);
    const viewport = this.root.getBoundingClientRect();
    this.showContextMenu(Math.min(viewport.right, Math.max(viewport.left, at.x)),
      Math.min(viewport.bottom, Math.max(viewport.top, at.y)), kind, true);
  }

  openCellFormat(tab?: "border"): void {
    if (this.sheet().protected || this.rejectLocked("range")) return;
    this.clearBorderTool();
    openCellFormatDialog(this, tab);
  }

  selectedChart(): SheetChart | undefined {
    return this.chartLayer.selection(this.sheet());
  }

  insertChart(kind?: ChartKind): void {
    if (this.rejectLocked("structure")) return;
    this.commitFormulaBar();
    this.commitEdit("none");
    const sheet = this.sheet();
    const selected = this.selection.range;
    const range = selected.multiple() ? selected.clone() : currentRegion(sheet, selected);
    const source = guessChartSource(sheet, range, kind);
    const selectedKind = kind ?? recommendChart(resolveChartData(sheet, source));
    const chart: SheetChart = {
      ...source,
      id: sheet.charts.reduce((max, item) => Math.max(max, item.id), -1) + 1,
      kind: selectedKind,
      title: t(CHART_TYPES.find((entry) => entry.id === selectedKind)!.label),
      legend: true,
      bounds: this.chartBounds(range),
    };
    this.chartEditor.open(sheet, chart, false, (value) => {
      if (this.sheet() !== sheet || !this.canMutateStructure()) return;
      const sourceRange = parseChartRange(value.ref) ?? range;
      const next = { ...value, bounds: this.chartBounds(sourceRange) };
      this.selectImage(undefined);
      this.history.do(new ChangeChartCommand(sheet, next.id, next, () => this.afterChange()));
      this.chartLayer.focus(next.id);
    });
  }

  editSelectedChart(): void {
    const chart = this.selectedChart();
    if (chart) this.configureChart(chart);
  }

  deleteSelectedChart(): void {
    const chart = this.selectedChart();
    if (chart) this.removeChart(chart);
  }

  private configureChart(chart: SheetChart): void {
    if (this.rejectLocked("structure")) return;
    const sheet = this.sheet();
    this.chartEditor.open(sheet, chart, true, (value) => {
      if (this.sheet() !== sheet || !sheet.charts.includes(chart) || !this.canMutateStructure()) return;
      this.history.do(new ChangeChartCommand(sheet, chart.id, value, () => this.afterChange()));
      this.chartLayer.focus(chart.id);
    });
  }

  private removeChart(chart: SheetChart): void {
    if (this.rejectLocked("structure")) return;
    const sheet = this.sheet();
    this.history.do(new ChangeChartCommand(sheet, chart.id, undefined, () => this.afterChange()));
    this.focusGrid();
  }

  private moveChart(chart: SheetChart, bounds: ImageRect): void {
    if (this.rejectLocked("structure")) return;
    const sheet = this.sheet();
    if (!sheet.charts.includes(chart)) return;
    const next = {
      ...bounds,
      x: Math.min(bounds.x, Math.max(0, sheet.contentWidth() - bounds.width)),
      y: Math.min(bounds.y, Math.max(0, sheet.contentHeight() - bounds.height)),
    };
    if (next.x === chart.bounds.x && next.y === chart.bounds.y
      && next.width === chart.bounds.width && next.height === chart.bounds.height) {
      this.render();
      return;
    }
    this.history.do(new ChangeChartCommand(sheet, chart.id, { ...chart, bounds: next }, () => this.afterChange()));
  }

  private chartBounds(range: CellRange): ImageRect {
    const sheet = this.sheet();
    const viewportWidth = this.scroll.clientWidth - INDEX_WIDTH;
    const viewportHeight = this.scroll.clientHeight - HEADER_HEIGHT;
    const width = Math.max(MIN_CHART_WIDTH, Math.min(470, viewportWidth - 24));
    const height = Math.max(MIN_CHART_HEIGHT, Math.min(295, viewportHeight - 24));
    const left = this.scrollX();
    const top = this.scrollY();
    const right = sheet.colLeft(range.eci + 1) + 14;
    const bottom = sheet.rowTop(range.eri) + sheet.rows.getHeight(range.eri) + 14;
    const fitsRight = right + width < left + viewportWidth;
    const fitsBelow = bottom + height < top + viewportHeight;
    const cascade = (sheet.charts.length % 5) * 14;
    return {
      width, height,
      x: fitsRight ? right : left + 16 + cascade,
      y: !fitsRight && fitsBelow ? bottom : Math.max(top + 14, sheet.rowTop(range.sri)) + cascade,
    };
  }

  selectImage(id: number | undefined): void {
    this.selectedImageId = id;
    if (id !== undefined) this.chartLayer.select();
  }

  pickImage(): void {
    if (this.rejectLocked("structure")) {
      return;
    }
    const input = document.createElement("input");
    input.type = "file";
    input.accept = "image/*";
    input.addEventListener("change", () => {
      const file = input.files?.[0];
      if (file) {
        void this.insertImageFromFile(file);
      }
    });
    input.click();
  }

  async insertImageFromFile(file: File): Promise<void> {
    if (!this.canMutateStructure()) return;
    const sheet = this.sheet();
    const url = await readFileDataUrl(file);
    const size = await measureImage(url);
    if (this.sheet() !== sheet || !this.canMutateStructure()) return;
    imageCache.prime(url, size.image);
    const max = DEFAULT_IMAGE_MAX;
    const scale = Math.min(1, max / Math.max(size.width, size.height, 1));
    const width = Math.max(1, size.width * scale);
    const height = Math.max(1, size.height * scale);
    const box = this.sheet().cellBox(this.selection.ri, this.selection.ci);
    const image = {
      id: this.sheet().images.nextId(),
      url,
      options: {
        left: INDEX_WIDTH + box.x + width / 2,
        top: HEADER_HEIGHT + box.y + height / 2,
        width: size.width,
        height: size.height,
        scaleX: scale,
        scaleY: scale,
      },
    };
    this.history.do(new AddImageCommand(this, image));
    this.selectedImageId = image.id;
    this.render();
    this.emitUi();
  }

  deleteSelectedImage(): void {
    if (this.rejectLocked("structure")) {
      return;
    }
    if (this.selectedImageId === undefined) {
      return;
    }
    const image = this.sheet().images.get(this.selectedImageId);
    if (!image) {
      return;
    }
    this.history.do(new DeleteImageCommand(this, image));
    this.selectedImageId = undefined;
    this.render();
    this.emitUi();
  }

  nudgeImage(dri: number, dci: number, step: number): void {
    if (!this.canMutateStructure() || this.selectedImageId === undefined) {
      return;
    }
    const image = this.sheet().images.get(this.selectedImageId);
    if (!image) {
      return;
    }
    const prev = { ...image.options };
    const next = {
      ...prev,
      left: prev.left + dci * step,
      top: prev.top + dri * step,
    };
    this.sheet().images.setOptions(this.selectedImageId, prev);
    this.history.do(new UpdateImageCommand(this, this.selectedImageId, next, prev));
  }

  pageRowCount(): number {
    const fsh = this.sheet().freezeTotalHeight();
    const viewH = Math.max(1, this.scroll.clientHeight - HEADER_HEIGHT);
    const start = this.sheet().findRowAt(this.scrollY() + fsh);
    const end = this.sheet().findRowAt(this.scrollY() + viewH);
    if (!start) {
      return 10;
    }
    return Math.max(1, (end?.ri ?? this.sheet().rows.len - 1) - start.ri);
  }

  finishImageDrag(id: number, prev: SheetImageOptions): void {
    const image = this.sheet().images.get(id);
    if (!image) {
      return;
    }
    const next = image.options;
    if (next.left === prev.left && next.top === prev.top && next.scaleX === prev.scaleX && next.scaleY === prev.scaleY) {
      this.render();
      return;
    }
    this.sheet().images.setOptions(id, prev);
    if (!this.canMutateStructure()) {
      this.render();
      return;
    }
    this.history.do(new UpdateImageCommand(this, id, next, prev));
  }

  clearSelection(mode: "contents" | "notes" | "formats" | "all" = "contents"): void {
    if (mode !== "contents" && this.sheet().protected) return;
    if (this.rejectLocked("range")) {
      return;
    }
    this.history.do(new ClearRangeCommand(this, this.selection.ranges().map((range) => range.clone()), mode));
  }

  copy(mode: "copy" | "cut" = "copy"): string {
    const payload = this.clipboard.copy(this.sheet(), this.selection.ranges(), mode);
    this.render();
    this.emitUi();
    return this.clipboard.toTsv(payload);
  }

  clipboardRange(): CellRange | undefined {
    const payload = this.clipboard.payload;
    if (!payload || payload.sheet !== this.sheet()) {
      return undefined;
    }
    return payload.range;
  }

  clearClipboard(): void {
    const hadClip = !!this.clipboard.payload;
    const hadPaint = !!this.paintFormat;
    this.clipboard.clear();
    this.cancelPaintFormat(false);
    if (hadClip || hadPaint) {
      this.render();
      this.emitUi();
    }
  }

  paintFormatRange(): CellRange | undefined {
    if (!this.paintFormat || this.paintFormat.sheet !== this.sheet()) {
      return undefined;
    }
    return this.paintFormat.range;
  }

  togglePaintFormat(): void {
    if (this.sheet().protected) return;
    if (this.paintFormat) {
      this.cancelPaintFormat();
      return;
    }
    this.commitEdit("none");
    const sheet = this.sheet();
    const range = this.selection.range.clone();
    const styles: Array<Array<CellStyle | undefined>> = [];
    for (let ri = range.sri; ri <= range.eri; ri += 1) {
      const row: Array<CellStyle | undefined> = [];
      for (let ci = range.sci; ci <= range.eci; ci += 1) {
        row.push(sheet.getCell(ri, ci)?.style === undefined ? undefined : cloneStyle(sheet.rawStyle(ri, ci)));
      }
      styles.push(row);
    }
    this.paintFormat = { sheet, range, styles };
    this.root.classList.add("is-paintformat");
    this.render();
    this.emitUi();
  }

  applyPaintFormat(): void {
    const paint = this.paintFormat;
    if (!paint || paint.sheet !== this.sheet()) {
      return;
    }
    if (this.rejectLocked("range")) {
      return;
    }
    const dest = this.selection.range;
    if (dest.sri === paint.range.sri && dest.sci === paint.range.sci && dest.eri === paint.range.eri && dest.eci === paint.range.eci) {
      return;
    }
    this.history.do(new PaintFormatCommand(this, dest.clone(), paint.styles));
    this.cancelPaintFormat();
  }

  private cancelPaintFormat(refresh = true): void {
    if (!this.paintFormat) {
      return;
    }
    this.paintFormat = null;
    this.root.classList.remove("is-paintformat");
    if (refresh) {
      this.render();
      this.emitUi();
    }
  }

  cut(): string {
    if (this.sheet().protected) return this.copy();
    if (this.rejectLocked("range")) {
      return this.copy();
    }
    const text = this.copy("cut");
    this.history.do(new ClearRangeCommand(this, this.selection.ranges().map((range) => range.clone()), "cut"));
    return text;
  }

  pasteCells(grid: Array<Array<import("../../model/Cell").Cell | undefined>>): void {
    if (grid.length === 0) {
      return;
    }
    const ri = this.selection.ri;
    const ci = this.selection.ci;
    const rows = grid.length;
    const cols = Math.max(...grid.map((row) => row.length));
    const range = new CellRange(ri, ci, ri + rows - 1, ci + cols - 1);
    if (!this.canEditRange(range)) {
      this.onLockedEdit?.();
      return;
    }
    if (this.sheet().dataValidations.length && !this.acceptsInput(grid.flatMap((row, r) =>
      row.map((cell, c) => ({ ri: ri + r, ci: ci + c, text: cell?.text ?? "", value: cell?.value }))))) return;
    this.history.do(new PasteCommand(this, ri, ci, grid, range));
    this.selection.setRange(ri, ci, range.eri, range.eci, this.sheet());
  }

  applyFill(source: CellRange, dest: CellRange, axis: FillAxis): void {
    this.fillPreview = undefined;
    if (this.sheet().protected || !this.canEditRange(dest)) {
      this.onLockedEdit?.();
      this.render();
      return;
    }
    if (source.equals(dest)) {
      this.render();
      return;
    }
    this.selection.setRange(dest.sri, dest.sci, dest.eri, dest.eci, this.sheet());
    this.history.do(new FillCommand(this, source.clone(), dest.clone(), axis));
  }

  pasteTsv(text: string): void {
    this.pasteCells(this.clipboard.fromTsv(text));
  }

  pasteInternal(mode: PasteMode = "all"): void {
    const payload = this.clipboard.payload;
    if (!payload) return;
    if (!payload.sourceRows.length) return;
    const sheet = this.sheet();
    if (sheet.protected) {
      if (mode === "all") this.pasteTsv(this.clipboard.toTsv());
      return;
    }
    const { ri, ci } = this.selection;
    const rows = mode === "transpose" ? payload.range.colCount() : payload.sourceRows.length;
    const cols = mode === "transpose" ? payload.sourceRows.length : payload.range.colCount();
    const dest = new CellRange(ri, ci, ri + rows - 1, ci + cols - 1);
    if (!this.canEditRange(dest)) {
      this.onLockedEdit?.();
      return;
    }
    if (sheet.merges.intersects(dest)) {
      window.alert(t("粘贴区域含合并单元格，请先取消合并。"));
      return;
    }
    const changes: CellReplacement[] = [];
    dest.each((row, col) => {
      const r = mode === "transpose" ? col - ci : row - ri;
      const c = mode === "transpose" ? row - ri : col - ci;
      const source = payload.cells[r][c];
      const next = mode === "all" || mode === "transpose" ? cloneCell(source) ?? {} : cloneCell(sheet.rows.getCell(row, col)) ?? {};
      if (next.comment && (mode === "all" || mode === "transpose")) {
        const original = payload.sheet.getCell(payload.sourceRows[r], payload.range.sci + c);
        if (payload.mode === "copy" || original?.comment?.root.id === next.comment.root.id) {
          next.comment = copyCellComment(next.comment);
        }
      }
      if (mode === "format" || mode === "all" || mode === "transpose") {
        const style = payload.sheet.styles[source?.style ?? -1];
        if (style) next.style = sheet.addStyle(style);
        else delete next.style;
      }
      if (mode !== "format") delete next.xlsResultOnly;
      if (mode === "values") {
        delete next.cachedFormula;
        const sourceStyle = payload.sheet.getCellStyle(payload.sourceRows[r], payload.range.sci + c);
        const value = source?.value ?? (cellIsFormula(source, sourceStyle) ? undefined : source?.text);
        next.value = typeof value === "number" ? value : undefined;
        next.text = value === undefined ? undefined : String(value);
        if (typeof value === "string" && (isFormula(value) || (value.trim() && Number.isFinite(Number(value))))) {
          next.style = sheet.addStyle({ ...sheet.rawStyle(row, col), numFmt: "@" });
        }
      } else if (mode !== "format") {
        const derived = payload.spillChildren?.has(`${r},${c}`);
        next.text = derived ? undefined : source?.text;
        next.value = derived ? undefined : source?.value;
        if (derived) delete next.formulaResult;
        if (payload.mode !== "cut" || derived) delete next.cachedFormula;
        else next.cachedFormula = source?.cachedFormula;
        if (next.text && cellIsFormula(source, payload.sheet.styles[source?.style ?? -1]) && payload.mode !== "cut") {
          next.text = translateFormula(next.text, row - payload.sourceRows[r], col - (payload.range.sci + c), payload.sheet.name);
          delete next.value;
        }
      }
      delete next.merge;
      changes.push({ ri: row, ci: col, cell: next });
    });
    if (mode !== "format" && sheet.dataValidations.length && !this.acceptsInput(changes.map(({ ri, ci, cell }) =>
      ({ ri, ci, text: cell?.text ?? "", value: cell?.value })))) return;
    this.selection.setRange(ri, ci, dest.eri, dest.eci, sheet);
    if (payload.mode === "cut") this.clipboard.clear();
    this.history.do(new ReplaceCellsCommand(this, changes));
  }

  addSheet(): void {
    if (!this.canChangeSheetTabs()) {
      return;
    }
    this.rememberSheetView();
    this.workbook.addSheet();
    this.restoreSheetView();
  }

  switchSheet(index: number): void {
    if (this.workbook.sheets[index]?.visibility !== "visible") return;
    if (index === this.workbook.activeIndex) {
      if (this.formulaSession?.source === "bar") this.writeFormulaSession();
      else if (this.formulaSession) this.editor.focus({ preventScroll: true });
      return;
    }
    const session = this.formulaSession;
    this.rememberSheetView(!!session);
    if (session) {
      this.formulaSession = { ...session, source: "bar" };
      this.editing = false;
      this.editor.classList.remove("is-on");
      this.root.classList.remove("is-editing");
    }
    this.workbook.setActive(index);
    this.restoreSheetView(true);
    if (session) this.writeFormulaSession();
  }

  setSheetHidden(index: number, hidden: boolean): void {
    if (!this.canChangeSheetTabs()) return;
    const sheet = this.workbook.sheets[index];
    if (!sheet || sheet.visibility === "veryHidden") return;
    const previous = this.sheet();
    this.rememberSheetView();
    if (!this.workbook.setSheetVisibility(index, hidden ? "hidden" : "visible")) return;
    if (this.sheet() === previous) this.afterChange();
    else this.restoreSheetView();
  }

  private rememberSheetView(keepFormula = false): void {
    this.cancelResize();
    this.clearBorderTool(false);
    if (!keepFormula) {
      this.formulaBarCommit?.();
      this.commitEdit("none");
    }
    this.sheetViews.set(this.sheet(), {
      selection: this.selection.clone(),
      left: this.scroll.scrollLeft,
      top: this.scroll.scrollTop,
    });
  }

  private restoreSheetView(viewOnly = false): void {
    this.menu.hide();
    this.printUi.close();
    this.cellSelect.hide();
    this.filterMenu.hide();
    this.noteEditor.hide();
    this.noteTip.hide();
    this.selectedImageId = undefined;
    this.cancelPaintFormat(false);
    const sheet = this.sheet();
    const view = this.sheetViews.get(sheet);
    if (view && view.selection.ranges().every(({ eri, eci }) => eri < sheet.rows.len && eci < sheet.cols.len)) {
      Object.assign(this.selection, view.selection.clone());
    } else {
      this.selection.set(sheet.visibleDimension("row", 0, 1) ?? 0, sheet.visibleDimension("column", 0, 1) ?? 0, sheet);
    }
    this.applyViewportZoom();
    this.syncSizer();
    this.scroll.scrollLeft = view?.left ?? 0;
    this.scroll.scrollTop = view?.top ?? 0;
    this.refreshChangedWorkbook(undefined, viewOnly);
  }

  renameSheet(index: number, name: string): boolean {
    if (!this.canChangeSheetTabs()) {
      return false;
    }
    const prev = this.workbook.sheets[index]?.name ?? "";
    if (!this.workbook.renameSheet(index, name)) {
      return false;
    }
    const next = this.workbook.sheets[index]?.name ?? name.trim();
    this.cellBadges.renameSheet(prev, next);
    if (prev !== next) this.engineInst.recalculate(this.sheet());
    this.afterChange();
    return true;
  }

  setSelectionPriority(priority: number): void {
    const next = parsePriorityMark(priority);
    if (!next) {
      return;
    }
    const allHave = this.selectionMarkOrigins().every((item) => this.sheet().getCellMark(item.ri, item.ci)?.priority === next);
    this.applySelectionMarks((current) => {
      const mark = { ...current };
      if (allHave) {
        delete mark.priority;
      } else {
        mark.priority = next;
      }
      return cloneMark(mark);
    });
  }

  setSelectionShape(shape: string): void {
    const next = parseShapeMark(shape);
    if (!next) {
      return;
    }
    const allHave = this.selectionMarkOrigins().every((item) => this.sheet().getCellMark(item.ri, item.ci)?.shape === next);
    this.applySelectionMarks((current) => {
      const mark = { ...current };
      if (allHave) {
        delete mark.shape;
      } else {
        mark.shape = next;
      }
      return cloneMark(mark);
    });
  }

  clearSelectionPriority(): void {
    this.applySelectionMarks((current) => cloneMark({ ...current, priority: undefined }));
  }

  clearSelectionShape(): void {
    this.applySelectionMarks((current) => cloneMark({ ...current, shape: undefined }));
  }

  setSelectionVerdict(verdict: string): void {
    const next = parseVerdictMark(verdict);
    if (!next) {
      return;
    }
    const allHave = this.selectionMarkOrigins().every((item) => this.sheet().getCellMark(item.ri, item.ci)?.verdict === next);
    this.applySelectionMarks((current) => {
      const mark = { ...current };
      if (allHave) {
        delete mark.verdict;
      } else {
        mark.verdict = next;
      }
      return cloneMark(mark);
    });
  }

  clearSelectionVerdict(): void {
    this.applySelectionMarks((current) => cloneMark({ ...current, verdict: undefined }));
  }

  unmarkSelection(): void {
    this.applySelectionMarks(() => undefined);
  }

  clearSheetMarks(): void {
    const patches = this.sheet().listCellMarks().map((item) => ({ ri: item.ri, ci: item.ci, mark: undefined }));
    if (!patches.length) {
      return;
    }
    this.history.do(new SetCellMarksCommand(this, patches));
  }

  private selectionMarkOrigins(): Array<{ ri: number; ci: number }> {
    const sheet = this.sheet();
    const seen = new Set<string>();
    const origins: Array<{ ri: number; ci: number }> = [];
    for (const range of this.selection.ranges()) {
      range.each((ri, ci) => {
        const origin = sheet.mergeOrigin(ri, ci);
        const key = `${origin.ri},${origin.ci}`;
        if (seen.has(key)) {
          return;
        }
        seen.add(key);
        origins.push(origin);
      });
    }
    return origins;
  }

  private applySelectionMarks(mutate: (current?: CellMark) => CellMark | undefined): void {
    const sheet = this.sheet();
    const patches = this.selectionMarkOrigins().flatMap((item) => {
      const current = sheet.getCellMark(item.ri, item.ci);
      const next = mutate(current);
      if (marksEqual(current, next)) {
        return [];
      }
      return [{ ri: item.ri, ci: item.ci, mark: next }];
    });
    if (!patches.length) {
      return;
    }
    this.history.do(new SetCellMarksCommand(this, patches));
  }

  private uniformSelectionMark(): CellMark | undefined {
    const origins = this.selectionMarkOrigins();
    if (!origins.length) {
      return undefined;
    }
    const first = this.sheet().getCellMark(origins[0].ri, origins[0].ci);
    if (isEmptyMark(first) || !first) {
      return undefined;
    }
    const samePriority = origins.every((item) => this.sheet().getCellMark(item.ri, item.ci)?.priority === first.priority);
    const sameShape = origins.every((item) => this.sheet().getCellMark(item.ri, item.ci)?.shape === first.shape);
    const sameVerdict = origins.every((item) => this.sheet().getCellMark(item.ri, item.ci)?.verdict === first.verdict);
    return cloneMark({
      priority: samePriority ? first.priority : undefined,
      shape: sameShape ? first.shape : undefined,
      verdict: sameVerdict ? first.verdict : undefined,
    });
  }

  commentsOnSheet(): AnchoredComment[] {
    const sheet = this.sheet();
    if (this.commentList?.sheet !== sheet || this.commentList.revision !== this.chartDataRevision) {
      this.commentList = { sheet, revision: this.chartDataRevision, entries: sheetComments(sheet) };
    }
    return this.commentList.entries;
  }

  commentSelection() {
    const { ri, ci } = this.noteCell();
    const cell = this.sheet().getCell(ri, ci);
    const canEdit = !this.sheet().protected && this.canEditCell(ri, ci);
    return {
      ri, ci, thread: cell?.comment,
      allowCreate: canEdit && !cell?.comment && !cellNoteText(cell),
      allowDelete: canEdit && !!cell?.comment,
    };
  }

  updateComment(sheet: Sheet, ri: number, ci: number, current?: CellComment, next?: CellComment): boolean {
    if (this.sheet() !== sheet || sheet.protected || !this.canEditCell(ri, ci)) return false;
    const cell = sheet.getCell(ri, ci);
    if (cell?.comment !== current || (next && cellNoteText(cell)) || current === next) return false;
    this.history.do(new SetCellCommentCommand(this, ri, ci, next));
    return true;
  }

  selectCommentCell(ri: number, ci: number): void {
    this.formulaBarCommit?.();
    this.commitEdit("none");
    this.selection.set(ri, ci, this.sheet());
    this.ensureVisible();
    this.render();
    this.emitUi();
  }

  navigateComment(direction: -1 | 1): boolean {
    const sheet = this.sheet();
    const entries = this.commentsOnSheet().filter(({ ri, ci }) => !sheet.isRowHidden(ri) && !sheet.cols.isHidden(ci));
    if (!entries.length) return false;
    if (direction < 0) entries.reverse();
    const origin = this.noteCell();
    const entry = entries.find(({ ri, ci }) => direction * (ri - origin.ri || ci - origin.ci) > 0) ?? entries[0];
    this.selectCommentCell(entry.ri, entry.ci);
    return true;
  }

  noteCell(): { ri: number; ci: number } {
    const origin = this.sheet().mergeOrigin(this.selection.ri, this.selection.ci);
    return { ri: origin.ri, ci: origin.ci };
  }

  editNote(): void {
    const { ri, ci } = this.noteCell();
    if (this.sheet().protected || !this.canEditCell(ri, ci)) {
      this.onLockedEdit?.();
      return;
    }
    if (this.sheet().getCell(ri, ci)?.comment) {
      this.onRequestComment?.(false);
      return;
    }
    this.formulaBarCommit?.();
    this.commitEdit("none");
    this.noteTip.hide();
    this.filterMenu.hide();
    this.cellSelect.hide();
    const text = cellNoteText(this.sheet().getCell(ri, ci));
    const screen = this.cellScreenRect(ri, ci);
    const at = this.viewportPoint(screen.x + screen.width, screen.y);
    this.noteEditor.show(ri, ci, text, at.x + 6, at.y);
  }

  private placeNoteEditor(): void {
    const anchor = this.noteEditor.anchor;
    if (!anchor) return;
    const screen = this.cellScreenRect(anchor.ri, anchor.ci);
    const at = this.viewportPoint(screen.x + screen.width, screen.y);
    this.noteEditor.move(at.x + 6, at.y);
  }

  deleteNote(): void {
    const { ri, ci } = this.noteCell();
    this.setCellNote(ri, ci, "");
  }

  setCellNote(ri: number, ci: number, text: string): void {
    if (this.sheet().protected || !this.canEditCell(ri, ci)) {
      this.onLockedEdit?.();
      return;
    }
    const current = cellNoteText(this.sheet().getCell(ri, ci));
    const next = text.trim();
    if (current === next || (next && this.sheet().getCell(ri, ci)?.comment)) {
      return;
    }
    this.history.do(new SetCellNoteCommand(this, ri, ci, next));
  }

  showNoteTip(ri: number, ci: number, clientX: number, clientY: number): void {
    if (this.noteEditor.open) {
      this.noteTip.hide();
      return;
    }
    const origin = this.sheet().mergeOrigin(ri, ci);
    const text = cellNoteText(this.sheet().getCell(origin.ri, origin.ci));
    if (!text || this.noteLayer.showing(this.sheet(), origin.ri, origin.ci)) {
      this.noteTip.hide();
      return;
    }
    this.noteTip.show(text, clientX + 12, clientY + 16);
  }

  noteReviewState(): { hasNotes: boolean; showingNote: boolean; showingAllNotes: boolean; canEditNote: boolean } {
    const sheet = this.sheet();
    const { ri, ci } = this.noteCell();
    return {
      hasNotes: this.noteLayer.notes(sheet, this.chartDataRevision).some((note) => !sheet.isRowHidden(note.ri)),
      showingNote: this.noteLayer.showing(sheet, ri, ci),
      showingAllNotes: this.noteLayer.showingAll(sheet),
      canEditNote: !sheet.protected && this.canEditCell(ri, ci) && !sheet.getCell(ri, ci)?.comment,
    };
  }

  navigateNote(direction: -1 | 1): void {
    const sheet = this.sheet();
    const notes = this.noteLayer.notes(sheet, this.chartDataRevision)
      .filter(({ ri, ci }) => !sheet.isRowHidden(ri) && !sheet.cols.isHidden(ci));
    if (!notes.length) return;
    const origin = this.noteCell();
    const ordered = direction === 1 ? notes : notes.reverse();
    const note = ordered.find(({ ri, ci }) => direction * (ri - origin.ri || ci - origin.ci) > 0) ?? ordered[0];
    this.formulaBarCommit?.();
    this.commitEdit("none");
    this.noteEditor.hide();
    this.noteTip.hide();
    this.selection.set(note.ri, note.ci, sheet);
    this.noteLayer.previewNote(sheet, note.ri, note.ci);
    this.ensureVisible();
    this.render();
    this.emitUi();
    this.focusCapture();
  }

  toggleCurrentNote(): void {
    const { ri, ci } = this.noteCell();
    if (!cellNoteText(this.sheet().getCell(ri, ci))) return;
    this.noteTip.hide();
    this.noteLayer.clearPreview();
    this.noteLayer.toggleOne(this.sheet(), ri, ci);
    this.render();
    this.emitUi();
  }

  toggleAllNotes(): void {
    this.noteTip.hide();
    this.noteLayer.clearPreview();
    this.noteLayer.toggleAll(this.sheet());
    this.render();
    this.emitUi();
  }

  hideNoteTip(): void {
    this.noteTip.hide();
  }

  setSelectionEditable(editable: boolean): void {
    if (this.isReadOnly() || this.sheet().protected || !this.editControlEnabled()) return;
    for (const range of this.selection.ranges()) {
      this.sheet().setRangeEditable(range, editable);
    }
    this.afterChange();
  }

  setSelectionTextEdit(): void {
    if (this.isReadOnly() || this.sheet().protected || !this.editControlEnabled()) return;
    for (const range of this.selection.ranges()) {
      this.sheet().setRangeEditable(range, true);
      this.sheet().setRangeControl(range, undefined);
    }
    this.afterChange();
  }

  setSelectionControl(control: CellControl): void {
    if (this.isReadOnly() || this.sheet().protected || !this.editControlEnabled()) return;
    for (const range of this.selection.ranges()) {
      this.sheet().setRangeControl(range, control);
    }
    this.afterChange();
  }

  requestDropdownOptions(): void {
    if (this.isReadOnly() || this.sheet().protected || !this.editControlEnabled()) return;
    const sheet = this.sheet();
    const range = this.selection.range.clone();
    const current = this.sheet().getCellControl(this.selection.ri, this.selection.ci);
    const options = current?.kind === "dropdown" ? current.options : [];
    this.onRequestDropdownOptions?.(options, (next) => {
      if (this.isReadOnly() || this.sheet() !== sheet || sheet.protected || !this.editControlEnabled()) return;
      sheet.setRangeControl(range, { kind: "dropdown", options: next });
      this.afterChange();
    });
  }

  toggleSwitchCell(): void {
    if (this.rejectLocked()) {
      return;
    }
    const { ri, ci } = this.selection;
    const sheet = this.sheet();
    if (sheet.getCellControl(ri, ci)?.kind !== "switch") {
      return;
    }
    const style = sheet.getCellStyle(ri, ci);
    const on = isSwitchOn(cellEditText(sheet.getCell(ri, ci), style));
    this.setCellText(switchCellText(!on));
  }

  openCellDropdown(): void {
    if (this.rejectLocked()) {
      return;
    }
    const { ri, ci } = this.selection;
    const sheet = this.sheet();
    const control = sheet.getCellControl(ri, ci);
    const native = control ? undefined : listValidationAt(sheet.dataValidations, ri, ci);
    if (control?.kind !== "dropdown" && !native) return;
    const options = control?.kind === "dropdown" ? control.options : validationOptions(this.workbook, sheet, native && validationFormula(native, ri, ci, sheet.name));
    const style = sheet.getCellStyle(ri, ci);
    const current = cellEditText(sheet.getCell(ri, ci), style);
    this.cellSelect.set(options, current);
    const box = sheet.cellBox(ri, ci);
    const screen = cellScreenXY(sheet, box.x, box.y, this.scroll.scrollLeft, this.scroll.scrollTop);
    const at = this.viewportPoint(screen.x, screen.y + box.height);
    this.cellSelect.show(at.x, at.y + 1, box.width * this.zoomFactor());
  }

  controlHitAt(clientX: number, clientY: number): "dropdown" | "switch" | undefined {
    if (this.isReadOnly()) return undefined;
    const { x, y } = this.pointerInGrid(clientX, clientY);
    const hit = this.hit.hit(this.sheet(), x, y, this.scrollX(), this.scrollY());
    if (hit?.kind !== "cell") {
      return undefined;
    }
    const control = this.sheet().getCellControlKind(hit.ri, hit.ci);
    if (!control) {
      return undefined;
    }
    const box = this.sheet().cellBox(hit.ri, hit.ci);
    const screen = cellScreenXY(this.sheet(), box.x, box.y, this.scroll.scrollLeft, this.scroll.scrollTop);
    const localX = x - screen.x;
    const localY = y - screen.y;
    if (control === "dropdown" && hitDropdownControl(localX, localY, box.width, box.height)) {
      return "dropdown";
    }
    if (control === "switch" && (hitSwitchControl(localX, localY, box.width, box.height) || !this.templateMode)) {
      return "switch";
    }
    return undefined;
  }

  markedRanges(): MarkedCellRange[] {
    const items: MarkedCellRange[] = [];
    for (const sheet of this.workbook.sheets) {
      for (const cell of sheet.listCellMarks()) {
        items.push({
          sheetName: sheet.name,
          range: xy2expr(cell.ci, cell.ri),
          ...(cell.mark.priority ? { priority: cell.mark.priority } : {}),
          ...(cell.mark.shape ? { shape: cell.mark.shape } : {}),
          ...(cell.mark.verdict ? { verdict: cell.mark.verdict } : {}),
        });
      }
    }
    return items;
  }

  applyCellPatches(items: Array<{
    sheetName: string;
    ref: string;
    text?: string;
    mark?: { priority?: unknown; shape?: unknown; verdict?: unknown } | null;
  }>): boolean {
    if (!items.length) return true;
    if (this.isReadOnly()) return false;
    const valueTargets: Array<{ sheet: Sheet; ri: number; ci: number; text: string }> = [];
    const markPatches: Array<{ sheet: Sheet; ri: number; ci: number; mark?: CellMark }> = [];
    for (const item of items) {
      const wanted = item.sheetName.trim();
      const rawRef = item.ref.trim().toUpperCase();
      const bang = rawRef.lastIndexOf("!");
      const ref = bang >= 0 ? rawRef.slice(bang + 1) : rawRef;
      if (!wanted || !ref) return false;
      const [ci, ri] = expr2xy(ref);
      if (ci < 0 || ri < 0 || !Number.isFinite(ci) || !Number.isFinite(ri)) return false;
      const sheet =
        this.workbook.sheets.find((entry) => entry.name === wanted)
        ?? this.workbook.sheets.find((entry) => entry.name.trim() === wanted)
        ?? (items.every((patch) => patch.sheetName.trim() === wanted) ? this.sheet() : undefined);
      if (!sheet) return false;
      if (sheet.isCellLocked(ri, ci)) return false;
      if (item.mark !== undefined) {
        const origin = sheet.mergeOrigin(ri, ci);
        markPatches.push({
          sheet,
          ri: origin.ri,
          ci: origin.ci,
          mark: cloneMark({
            priority: parsePriorityMark(item.mark?.priority),
            shape: parseShapeMark(item.mark?.shape),
            verdict: parseVerdictMark(item.mark?.verdict),
          }),
        });
        continue;
      }
      // Agent 补丁只同步服务端已写入的值，不受模版填报锁限制；锁失败会整表重载。
      valueTargets.push({ sheet, ri, ci, text: item.text ?? "" });
    }
    if (valueTargets.length) {
      this.history.do(new ApplyCellPatchesCommand(this, valueTargets));
    }
    if (markPatches.length) {
      this.history.do(new SetCellMarksCommand(this, markPatches, { persistOnHistory: true }));
    }
    const first = valueTargets[0] ?? markPatches[0];
    if (first) {
      const index = this.workbook.sheets.indexOf(first.sheet);
      if (first.sheet.visibility === "visible") {
        this.workbook.setActive(index);
        this.selection.set(first.ri, first.ci, first.sheet);
        this.ensureVisible();
      }
    }
    this.render();
    this.emitUi();
    return true;
  }

  applyReconcileBadges(items: ReconcileBadge[]): void {
    if (this.isReadOnly()) return;
    const bySheet = new Map<string, Array<{ ri: number; ci: number }>>();
    for (const item of items) {
      const sheetName = item.sheetName.trim();
      const ref = item.ref.trim().toUpperCase();
      if (!sheetName || !ref) continue;
      const [ci, ri] = expr2xy(ref);
      if (ci < 0 || ri < 0 || !Number.isFinite(ci) || !Number.isFinite(ri)) continue;
      const list = bySheet.get(sheetName) ?? [];
      list.push({ ri, ci });
      bySheet.set(sheetName, list);
    }
    for (const [sheetName, cells] of bySheet) {
      const wanted = sheetName.trim();
      const sheet =
        this.workbook.sheets.find((item) => item.name === wanted)
        ?? this.workbook.sheets.find((item) => item.name.trim() === wanted)
        ?? (bySheet.size === 1 ? this.sheet() : undefined);
      sheet?.setSessionCheckmarks(cells);
    }
    this.cellBadges.setChecks(items);
    this.sheet().refreshFilterView();
    this.render();
  }

  listSheetNames(): string[] {
    return this.workbook.sheets.map((sheet) => sheet.name).filter((name) => name !== CHECKMARKS_SHEET && name !== CELL_MARKS_SHEET);
  }

  getSheetHeaders(sheetName?: string): string[] {
    const wanted = sheetName?.trim();
    const sheet = (wanted ? this.workbook.sheets.find((item) => item.name === wanted) : undefined) ?? this.sheet();
    const headers: string[] = [];
    const seen = new Set<string>();
    for (let ci = 0; ci < sheet.cols.len; ci += 1) {
      const text = cellDisplay(sheet.getCell(0, ci), sheet.getCellStyle(0, ci)).replace(/\s+/g, " ").trim();
      const key = text.replace(/\s+/g, "");
      if (!text || seen.has(key)) continue;
      seen.add(key);
      headers.push(text);
    }
    return headers;
  }

  deleteSheet(index: number): boolean {
    if (!this.canChangeSheetTabs()) {
      return false;
    }
    const target = this.workbook.sheets[index];
    if (!target || (target.visibility === "visible" && this.workbook.visibleSheetIndices().length <= 1)) {
      return false;
    }
    this.formulaBarCommit?.();
    this.commitEdit("none");
    const previous = this.sheet();
    this.workbook.deleteSheet(index);
    this.engineInst.recalculate(this.sheet());
    if (this.sheet() === previous) this.afterChange();
    else this.restoreSheetView();
    return true;
  }

  deleteActiveSheet(): void {
    this.deleteSheet(this.workbook.activeIndex);
  }

  moveSheet(from: number, to: number): boolean {
    if (!this.canChangeSheetTabs()) {
      return false;
    }
    if (!this.workbook.moveSheet(from, to)) {
      return false;
    }
    this.afterChange();
    return true;
  }

  formatState(): FormatState {
    const style = this.sheet().getCellStyle(this.selection.ri, this.selection.ci);
    const cell = this.sheet().getCell(this.selection.ri, this.selection.ci);
    const uniformMark = this.uniformSelectionMark();
    const origins = this.selectionMarkOrigins();
    const note = this.noteCell();
    return {
      caption: this.caption,
      pageLayout: this.sheet().pageLayout,
      formulaBarVisible: this.formulaBarVisible,
      recentFunctions: this.recentFunctions,
      showFormulas: this.sheet().showFormulas,
      captionMeta: this.captionMeta,
      address: this.formulaSession && this.formulaSession.anchorSheet !== this.sheet().name
        ? `${this.formulaSession.anchorSheet}!${xy2expr(this.formulaSession.anchorCi, this.formulaSession.anchorRi)}`
        : xy2expr(this.selection.ci, this.selection.ri),
      formula: this.formulaSession?.text ?? (this.editing ? this.editor.value
        : this.sheet().isCellContentHidden(this.selection.ri, this.selection.ci) ? "" : cellEditText(cell, style)),
      display: cellDisplay(cell, style),
      numFmt: style.numFmt ?? "General",
      fontFamily: style.font?.name ?? DEFAULT_STYLE.font.name ?? "Arial",
      fontSizePt: style.font?.size ?? 10,
      bold: !!style.font?.bold,
      italic: !!style.font?.italic,
      underline: !!style.underline,
      strike: !!style.strike,
      color: style.color ?? DEFAULT_STYLE.color,
      bgcolor: style.bgcolor ?? DEFAULT_STYLE.bgcolor,
      align: this.sheet().cellAlign(this.selection.ri, this.selection.ci),
      valign: style.valign ?? "middle",
      textwrap: !!style.textwrap,
      canUndo: this.history.canUndo(),
      canRedo: this.history.canRedo(),
      hasSelectedChart: !!this.selectedChart() && this.canMutateStructure(),
      hasClipboard: !!this.clipboard.payload,
      merged: !!this.sheet().merges.getFirstIncludes(this.selection.ri, this.selection.ci),
      sheetNames: this.workbook.sheets.map((item) => item.name),
      visibleSheetCount: this.workbook.visibleSheetIndices().length,
      activeSheet: this.workbook.activeIndex,
      autoFilter: this.sheet().autoFilter.active(),
      freeze: this.sheet().freezeIsActive(),
      paintFormat: !!this.paintFormat,
      borderTool: this.borderTool,
      borderLine: this.borderLine,
      borderColor: this.borderColor,
      lastBorder: this.lastBorder,
      selectionPriority: uniformMark?.priority,
      selectionShape: uniformMark?.shape,
      selectionVerdict: uniformMark?.verdict,
      selectionMarked: origins.some((item) => !isEmptyMark(this.sheet().getCellMark(item.ri, item.ci))),
      selectionHasNote: !!cellNoteText(this.sheet().getCell(note.ri, note.ci)),
      canChangeSheetTabs: this.canChangeSheetTabs(),
      structureProtected: this.workbook.structureProtected,
      structurePasswordRequired: this.workbook.structurePasswordRequired,
      sheetProtected: this.sheet().protected,
      sheetPasswordRequired: !!(this.sheet().protection.password || this.sheet().protection.hashValue),
      readOnlyRecommended: this.workbook.readOnlyRecommended,
      writeReserved: this.workbook.writeReserved,
      hostReadOnly: this.readOnlyMode,
      markCount: this.workbook.sheets.reduce((total, sheet) => total + sheet.listCellMarks().length, 0),
      templateLocked: this.isFillLocked(),
      readOnly: this.isReadOnly(),
      templateMode: this.templateMode,
      editControl: this.editControlEnabled(),
      selectionEditable: this.sheet().hasEditable(this.selection.ri, this.selection.ci),
      cellEditable: this.canEditCell(),
      cellControl: this.sheet().getCellControl(this.selection.ri, this.selection.ci)?.kind,
    };
  }

  ensureVisible(): void {
    const sheet = this.sheet();
    const box = sheet.cellBox(this.selection.focusRi, this.selection.focusCi);
    const fsw = sheet.freezeTotalWidth();
    const fsh = sheet.freezeTotalHeight();
    const viewW = this.scroll.clientWidth - INDEX_WIDTH;
    const viewH = this.scroll.clientHeight - HEADER_HEIGHT;
    let x = this.scroll.scrollLeft;
    let y = this.scroll.scrollTop;
    if (box.x >= fsw) {
      if (box.x - x < fsw) {
        x = box.x - fsw;
      } else if (box.x + box.width - x > viewW) {
        x = box.x + box.width - viewW;
      }
    }
    if (box.y >= fsh) {
      if (box.y - y < fsh) {
        y = box.y - fsh;
      } else if (box.y + box.height - y > viewH) {
        y = box.y + box.height - viewH;
      }
    }
    this.scroll.scrollLeft = Math.max(0, x);
    this.scroll.scrollTop = Math.max(0, y);
  }

  cellScreenRect(ri = this.selection.ri, ci = this.selection.ci): { x: number; y: number; width: number; height: number } {
    const sheet = this.sheet();
    const box = sheet.cellBox(ri, ci);
    const screen = cellScreenXY(sheet, box.x, box.y, this.scroll.scrollLeft, this.scroll.scrollTop);
    return {
      x: screen.x,
      y: screen.y,
      width: box.width,
      height: box.height,
    };
  }

  private viewportPoint(x: number, y: number): { x: number; y: number } {
    const rect = this.scroll.getBoundingClientRect();
    const zoom = this.zoomFactor();
    return { x: rect.left + x * zoom, y: rect.top + y * zoom };
  }

  placeCapture(): void {
    const rect = this.cellScreenRect();
    this.capture.style.left = `${rect.x}px`;
    this.capture.style.top = `${rect.y}px`;
    if (this.capture.classList.contains("is-ime")) {
      this.capture.style.width = `${Math.max(rect.width, 40)}px`;
      this.capture.style.height = `${Math.max(rect.height, 20)}px`;
    } else {
      this.capture.style.width = "0px";
      this.capture.style.height = "0px";
    }
  }

  private placeEditor(): void {
    const rect = this.cellScreenRect();
    this.editor.style.left = `${rect.x}px`;
    this.editor.style.top = `${rect.y}px`;
    const style = this.sheet().getCellStyle(this.selection.ri, this.selection.ci);
    this.editor.style.font = styleFontCss(style);
    this.editor.style.color = style.color ?? DEFAULT_STYLE.color;
    this.editor.style.textAlign = this.sheet().cellAlign(this.selection.ri, this.selection.ci);
    const markReserve = cellMarkBadgeReserve(
      rect.width,
      rect.height,
      this.sheet().displayCellMark(this.selection.ri, this.selection.ci),
    );
    this.editor.style.paddingRight = `${Math.max(4, markReserve)}px`;
    const wrapping = !!style.textwrap || hasExplicitBreak(this.editor.value);
    this.editor.classList.toggle("is-wrap", wrapping);
    this.editor.wrap = wrapping ? "soft" : "off";
    const available = Math.max(rect.width, this.scroll.clientWidth - rect.x - 8);
    const textWidth = this.measureEditorTextWidth(this.editor.value);
    const lineHeight = Number.parseFloat(getComputedStyle(this.editor).lineHeight) || 16;
    const sized = {
      cellWidth: rect.width,
      cellHeight: rect.height,
      textWidth,
      available,
      wrap: wrapping,
      lineHeight,
    };
    const { width } = editorBoxSize({ ...sized, lineCount: 1 });
    const lines = wrapping
      ? wrapLines(
        { measureText: (text) => this.editorMeasure.measureText(text || " ").width },
        this.editor.value,
        Math.max(1, width - 12),
        !!style.textwrap,
      ).length
      : 1;
    const { height } = editorBoxSize({ ...sized, lineCount: lines });
    this.editor.style.width = `${width}px`;
    this.editor.style.height = `${height}px`;
    if (document.activeElement === this.editor) this.formulaAssist.refresh(this.editor);
  }

  private measureEditorTextWidth(text: string): number {
    const style = getComputedStyle(this.editor);
    this.editorMeasure.font = `${style.fontStyle} ${style.fontWeight} ${style.fontSize} ${style.fontFamily}`;
    let max = 0;
    for (const line of text.split("\n")) {
      max = Math.max(max, this.editorMeasure.measureText(line || " ").width);
    }
    return max;
  }

  private contentExtent(axis: "height" | "width"): number {
    const sheet = this.sheet();
    const horizontal = axis === "width";
    const gridSize = horizontal ? sheet.contentWidth() : sheet.contentHeight();
    const farthest = sheet.charts.reduce((extent, { bounds }) =>
      Math.max(extent, (horizontal ? bounds.x : bounds.y) + bounds[axis]), gridSize);
    return farthest + (horizontal ? INDEX_WIDTH : HEADER_HEIGHT);
  }

  private scrollExtent(axis: "height" | "width"): number {
    const clippedHeader = this.sheet().pageLayout.showHeadings ? 0 : axis === "width" ? INDEX_WIDTH : HEADER_HEIGHT;
    return (this.contentExtent(axis) - clippedHeader) * this.zoomFactor();
  }

  private syncSizer(): void {
    this.sizer.style.width = `${this.contentExtent("width")}px`;
    this.sizer.style.height = `${this.contentExtent("height")}px`;
  }

  private onScroll = (): void => {
    this.menu.hide(true);
    this.filterMenu.hide();
    this.cellSelect.hide();
    this.noteTip.hide();
    if (this.editing) {
      this.placeEditor();
    }
    this.render();
  };

  private onResize = (): void => {
    this.render();
  };

  private onMenu(action: MenuAction, value?: string): void {
    switch (action) {
      case "edit-cell": this.enterEdit(); break;
      case "open-link": {
        const { ri, ci } = this.commentSelection();
        const link = this.sheet().getCell(ri, ci)?.hyperlink;
        if (!link) break;
        if (link.startsWith("#")) {
          const target = internalLinkLocation(this.workbook, this.sheet(), link);
          if (target) this.revealCell(target.index, target.ri, target.ci);
        } else if (/^(?:https?:|mailto:|tel:)/i.test(link)) {
          window.open(link, "_blank", "noopener,noreferrer");
        }
        break;
      }
      case "format-cells": this.openCellFormat(); break;
      case "find": this.openFind("find"); break;
      case "append-row":
        if (this.rejectLocked("structure")) break;
        if (this.onRequestAppendRows) this.onRequestAppendRows();
        else this.appendRowsBelow(1);
        break;
      case "hide-rows": this.setDimensionsHidden("row", true); break;
      case "hide-columns": this.setDimensionsHidden("column", true); break;
      case "unhide-rows": this.setDimensionsHidden("row", false); break;
      case "unhide-columns": this.setDimensionsHidden("column", false); break;
      case "unhide-all-rows": this.setDimensionsHidden("row", false, true); break;
      case "unhide-all-columns": this.setDimensionsHidden("column", false, true); break;
      case "merge": this.mergeSelection(); break;
      case "unmerge": this.unmergeSelection(); break;
      case "insert-image": this.pickImage(); break;
      case "delete-image": this.deleteSelectedImage(); break;
      case "autofilter": this.toggleAutoFilter(); break;
      case "filter-view": this.openFilterMenu(this.selection.ci); break;
      case "freeze": this.toggleFreeze(); break;
      case "set-priority": {
        const priority = parsePriorityMark(value);
        if (priority) this.setSelectionPriority(priority);
        break;
      }
      case "set-shape": {
        const shape = parseShapeMark(value);
        if (shape) this.setSelectionShape(shape);
        break;
      }
      case "set-verdict": {
        const verdict = parseVerdictMark(value);
        if (verdict) this.setSelectionVerdict(verdict);
        break;
      }
      case "unmark": this.unmarkSelection(); break;
      case "unmark-sheet": this.clearSheetMarks(); break;
      case "cell-comment": this.onRequestComment?.(this.commentSelection().allowCreate); break;
      case "delete-cell-comment": {
        const { ri, ci, thread } = this.commentSelection();
        if (thread) this.updateComment(this.sheet(), ri, ci, thread);
        break;
      }
      case "edit-note": this.editNote(); break;
      case "toggle-note": this.toggleCurrentNote(); break;
      case "delete-note": this.deleteNote(); break;
      case "control-text": this.setSelectionTextEdit(); break;
      case "control-dropdown": this.requestDropdownOptions(); break;
      case "control-switch": this.setSelectionControl({ kind: "switch" }); break;
      case "deny-edit": this.setSelectionEditable(false); break;
      default: this.homeCommands.run(action); break;
    }
  }

}

export interface FormatState {
  caption: string;
  pageLayout?: PageLayout;
  formulaBarVisible?: boolean;
  recentFunctions?: readonly string[];
  showFormulas?: boolean;
  captionMeta: Array<{ label: string; value: string }>;
  address: string;
  formula: string;
  display: string;
  numFmt: string;
  fontFamily: string;
  fontSizePt: number;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strike: boolean;
  color: string;
  bgcolor: string;
  align: string;
  valign: string;
  textwrap: boolean;
  canUndo: boolean;
  canRedo: boolean;
  hasSelectedChart: boolean;
  hasClipboard: boolean;
  merged: boolean;
  sheetNames: string[];
  visibleSheetCount: number;
  activeSheet: number;
  autoFilter: boolean;
  freeze: boolean;
  paintFormat: boolean;
  borderTool?: BorderTool;
  borderLine: BorderLine;
  borderColor: string;
  lastBorder: BorderMode;
  selectionPriority?: CellPriorityMark;
  selectionShape?: CellShapeMark;
  selectionVerdict?: CellVerdictMark;
  selectionMarked: boolean;
  selectionHasNote: boolean;
  canChangeSheetTabs: boolean;
  structureProtected: boolean;
  structurePasswordRequired: boolean;
  sheetProtected: boolean;
  sheetPasswordRequired: boolean;
  readOnlyRecommended: boolean;
  writeReserved: boolean;
  hostReadOnly: boolean;
  markCount: number;
  templateLocked: boolean;
  readOnly: boolean;
  templateMode: boolean;
  editControl: boolean;
  selectionEditable: boolean;
  cellEditable: boolean;
  cellControl?: "dropdown" | "switch";
}

function readFileDataUrl(file: File): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result));
    reader.onerror = () => reject(reader.error ?? new Error(t("读取图片失败")));
    reader.readAsDataURL(file);
  });
}

function measureImage(url: string): Promise<{ width: number; height: number; image: HTMLImageElement }> {
  return new Promise((resolve, reject) => {
    const image = new Image();
    image.onload = () => resolve({ width: image.naturalWidth || 200, height: image.naturalHeight || 200, image });
    image.onerror = () => reject(new Error(t("图片无法加载")));
    image.src = url;
  });
}

function formatToPatch(action: FormatAction, current: CellStyle): CellStyle {
  if (action.type === "bold") {
    return { font: { bold: !current.font?.bold } };
  }
  if (action.type === "italic") {
    return { font: { italic: !current.font?.italic } };
  }
  if (action.type === "underline") {
    return { underline: !current.underline };
  }
  if (action.type === "setUnderline") {
    return { underline: action.value };
  }
  if (action.type === "indent") {
    return { indent: Math.max(0, Math.min(15, (current.indent ?? 0) + action.value)) };
  }
  if (action.type === "rotation") {
    return { rotation: action.value };
  }
  if (action.type === "strike") {
    return { strike: !current.strike };
  }
  if (action.type === "textwrap") {
    return { textwrap: !current.textwrap };
  }
  if (action.type === "align") {
    return { align: action.value };
  }
  if (action.type === "valign") {
    return { valign: action.value };
  }
  if (action.type === "color") {
    return { color: action.value };
  }
  if (action.type === "bgcolor") {
    return { bgcolor: action.value === "none" ? undefined : action.value };
  }
  if (action.type === "fontFamily") {
    return { font: { name: action.value } };
  }
  if (action.type === "fontSizePt") {
    return { font: { size: action.value } };
  }
  if (action.type === "numFmt") {
    return { numFmt: action.value, ...numericFormatAlign(action.value) };
  }
  if (action.type === "decimal") {
    return { numFmt: bumpDecimalPlaces(current.numFmt, action.value) };
  }
  return {};
}

function numericFormatAlign(code: string): Pick<CellStyle, "align"> {
  return isNumericDisplayFormat(code) ? { align: "right" } : {};
}

