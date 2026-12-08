import {
  MARGIN_PRESETS,
  PAGE_FONTS,
  PAGE_PALETTES,
  PAGE_THEMES,
  PAPERS,
  type PageLayoutPatch,
} from "../../model/PageLayout";
import type { Workspace } from "../workspace/Workspace";
import { PageSetupDialog } from "./PageSetupDialog";

export class PageLayoutCommands {
  private readonly dialog: PageSetupDialog;

  constructor(private readonly workspace: Workspace) {
    this.dialog = new PageSetupDialog(workspace.overlayHost);
  }

  run(command: string): void {
    const ws = this.workspace;
    const sheet = ws.sheet();
    const layout = sheet.pageLayout;
    const [kind, value] = command.split("/");
    let patch: PageLayoutPatch | undefined;
    if (kind === "theme") {
      const theme = PAGE_THEMES.find(({ palette }) => palette === value);
      if (theme) patch = { palette: theme.palette, font: theme.font };
    } else if (kind === "palette") {
      const colors = PAGE_PALETTES.find(({ id }) => id === value);
      if (colors) patch = { palette: colors.id };
    } else if (kind === "font" && PAGE_FONTS.some((font) => font === value)) {
      patch = { font: value };
    } else if (kind === "margin") {
      const preset = MARGIN_PRESETS.find(({ id }) => id === value);
      if (preset) patch = { margins: { ...preset.margins } };
      else this.openSetup("top");
    } else if (kind === "paper") {
      const paper = PAPERS.find(({ id }) => id === value);
      if (paper) patch = { paper: paper.id };
    } else if (kind === "orientation" && (value === "portrait" || value === "landscape")) {
      patch = { orientation: value };
    } else if (kind === "area") {
      const ranges = ws.selection.ranges().map((range) => range.toString());
      if (value === "set") patch = { printAreas: ranges };
      if (value === "add") patch = { printAreas: [...layout.printAreas, ...ranges] };
      if (value === "clear") patch = { printAreas: [] };
    } else if (kind === "break") {
      const { sri, sci } = ws.selection.range;
      if (value === "row") patch = { rowBreaks: [...layout.rowBreaks, sri] };
      if (value === "column") patch = { columnBreaks: [...layout.columnBreaks, sci] };
      if (value === "remove") patch = {
        rowBreaks: layout.rowBreaks.filter((row) => row !== sri),
        columnBreaks: layout.columnBreaks.filter((column) => column !== sci),
      };
      if (value === "reset") patch = { rowBreaks: [], columnBreaks: [] };
    } else if (kind === "background") {
      if (value === "set") ws.pickPageBackground();
      if (value === "clear") patch = { background: undefined };
    } else if (kind === "setup") {
      this.openSetup(value === "titles" ? "repeatRows" : "paper");
    }
    if (patch) ws.applyPageLayout(patch);
  }

  change(field: string, value: string | boolean): void {
    if ((field === "fitWidth" || field === "fitHeight") && typeof value === "string") {
      this.workspace.applyPageLayout({ [field]: Number(value) || 0 });
    }
    if (typeof value === "boolean" &&
      (field === "showGridLines" || field === "showHeadings" || field === "printGridLines" || field === "printHeadings")) {
      this.workspace.applyPageLayout({ [field]: value });
    }
  }

  private openSetup(focus: "paper" | "top" | "repeatRows"): void {
    const ws = this.workspace;
    ws.commitFormulaBar();
    ws.commitEdit("none");
    const sheet = ws.sheet();
    this.dialog.open(sheet, focus, (patch) => {
      if (ws.sheet() === sheet) ws.applyPageLayout(patch);
    });
  }
}
