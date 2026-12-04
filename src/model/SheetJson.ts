import type { AutoFilterJson } from "./AutoFilter";
import type { Cell } from "./Cell";
import type { ConditionalRule, StyledTable } from "./HomeStyles";
import type { PageLayout } from "./PageLayout";
import type { SheetViewMode } from "./SheetView";
import type { CellStyle } from "./CellStyle";
import type { SheetChart } from "./SheetChart";
import type { FileSharing, SheetProtection, WorkbookProtection } from "./WorkbookProtection";
import type { SheetVisibility } from "./Sheet";
import type { SheetImage } from "./SheetImage";
import type { DataValidation, DefinedName } from "./WorkbookMetadata";

export interface SheetJson {
  name: string;
  table?: string;
  filters?: Record<string, string | number>;
  styles?: CellStyle[];
  conditionalRules?: ConditionalRule[];
  styledTables?: StyledTable[];
  merges?: string[];
  cols?: Record<string, unknown>;
  rows?: Record<string, unknown>;
  uploadimages?: SheetImage[];
  charts?: SheetChart[];
  pageLayout?: PageLayout;
  viewZoom?: number;
  viewMode?: SheetViewMode;
  showFormulas?: boolean;
  workbookProtection?: WorkbookProtection;
  fileSharing?: FileSharing;
  visibility?: SheetVisibility;
  sheetProtection?: SheetProtection;
  definedNames?: DefinedName[];
  dataValidations?: DataValidation[];
  autofilter?: AutoFilterJson;
  freeze?: string;
  checkmarks?: string[];
  editables?: string[];
  cellControls?: Array<{ ref: string; kind: string; options?: string[] }>;
  cellMarks?: Array<{ ref: string; priority?: number; shape?: string; verdict?: string }>;
}

export type WorkbookJson = SheetJson[];

export interface CellJson extends Cell {}
