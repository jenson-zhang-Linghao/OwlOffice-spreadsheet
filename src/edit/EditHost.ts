import type { FormulaEngine } from "../formula/FormulaEngine";
import type { Sheet } from "../model/Sheet";
import type { Workbook } from "../model/Workbook";

export interface EditHost {
  readonly workbook?: Workbook;
  sheet(): Sheet;
  engine(): FormulaEngine;
  afterChange(): void;
}
