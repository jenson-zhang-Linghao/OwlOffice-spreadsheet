import { isFormula } from "../model/Cell";
import { syncLiteralValue } from "../model/InputParse";
import { isTextFormat } from "../model/NumberFormat";
import type { Sheet } from "../model/Sheet";
import type { Workbook } from "../model/Workbook";
import { collectFormulaPrecedents, refreshLiteralValue, resolveDepSheet, type RangeWatch } from "./deps";
import type { Ast } from "./Ast";
import { cellEvalKey, Evaluator, FormulaError, storeFormulaValue, stringifyValue, type EvalCachePolicy } from "./Evaluator";
import { errorValue } from "./functions";
import { Lexer } from "./Lexer";
import { Parser } from "./Parser";
import { resolveNamedReference } from "./definedNames";
import { isUniqueFormula } from "./unique";

export type RecalcOrigin = {
  sheet: Sheet;
  ri: number;
  ci: number;
};

type FormulaLoc = RecalcOrigin;

export class FormulaEngine {
  workbook?: Workbook;
  lastDirtyCount = 0;

  private graphReady = false;
  private valuesReady = false;
  private readonly dependents = new Map<string, Set<string>>();
  private readonly formulaLocs = new Map<string, FormulaLoc>();
  private readonly uniqueAnchors = new Map<string, FormulaLoc>();
  private readonly formulaPrecedents = new Map<string, { points: string[]; ranges: RangeWatch[] }>();
  private rangeWatchers: RangeWatch[] = [];
  private readonly astCache = new Map<string, Ast>();

  attach(workbook: Workbook | undefined, valuesReady = false): void {
    this.workbook = workbook;
    this.valuesReady = valuesReady;
    this.invalidateGraph();
  }

  recalculate(sheet: Sheet): void {
    this.rebuildGraph(sheet);
    this.recalculateValues(sheet);
    this.lastDirtyCount = -1;
  }

  recalculateValues(sheet: Sheet): void {
    this.recalculateSheets(this.allTables(sheet), undefined);
    this.valuesReady = true;
  }

  recalculateCurrentSheet(sheet: Sheet): void {
    this.rebuildGraph(sheet);
    const dirty = new Set<string>();
    for (const [key, origin] of this.formulaLocs) {
      if (origin.sheet === sheet) dirty.add(key);
    }
    this.recalculateSheets(this.allTables(sheet), dirty);
    this.lastDirtyCount = dirty.size;
  }

  recalculateAt(origins: RecalcOrigin[]): void {
    if (!origins.length) {
      return;
    }
    if (!this.graphReady) {
      if (!this.valuesReady) {
        this.recalculate(origins[0].sheet);
        return;
      }
      this.rebuildGraph(origins[0].sheet);
    }
    const dirty = new Set<string>();
    const tables = this.allTables(origins[0].sheet);
    const hadSpills = tables.some((sheet) => sheet.spills.active);
    for (const origin of origins) {
      this.bindFormula(origin.sheet, origin.ri, origin.ci);
      this.markDirtyFrom(origin.sheet, origin.ri, origin.ci, dirty);
    }
    this.lastDirtyCount = dirty.size;
    for (const origin of origins) {
      refreshLiteralValue(origin.sheet, origin.ri, origin.ci);
    }
    this.recalculateSheets(tables, hadSpills || this.uniqueAnchors.size ? undefined : dirty);
  }

  evaluateText(sheet: Sheet, text: string): string | number {
    if (!isFormula(text)) {
      const n = Number(text);
      return Number.isFinite(n) && text.trim() !== "" ? n : text;
    }
    try {
      const ast = this.parseBody(text.slice(1));
      return stringifyValue(this.evaluator(sheet, this.allTables(sheet)).evaluate(ast));
    } catch (error) {
      return error instanceof FormulaError ? error.code : "#VALUE!";
    }
  }

  private allTables(fallback: Sheet): Sheet[] {
    return this.workbook?.sheets?.length ? this.workbook.sheets : [fallback];
  }

  private evaluator(
    sheet: Sheet,
    tables: Sheet[],
    visiting = new Set<string>(),
    policy?: EvalCachePolicy,
  ): Evaluator {
    return new Evaluator(
      sheet,
      tables,
      visiting,
      policy,
      (body) => this.parseBody(body),
      this.workbook,
    );
  }

  private parseBody(body: string): Ast {
    const cached = this.astCache.get(body);
    if (cached) {
      return cached;
    }
    const ast = new Parser(new Lexer(body).tokenize()).parse();
    this.astCache.set(body, ast);
    return ast;
  }

  private recalculateSheets(tables: Sheet[], dirty: Set<string> | undefined): void {
    const visiting = new Set<string>();
    if (this.uniqueAnchors.size || tables.some((sheet) => sheet.spills.active)) dirty = undefined;
    const policy = dirty ? { dirty, computed: new Set<string>() } : undefined;
    if (policy) {
      for (const key of policy.dirty) {
        const loc = this.formulaLocs.get(key);
        if (!loc) {
          continue;
        }
        try {
          this.evaluator(loc.sheet, tables, visiting, policy).cellValue(loc.ri, loc.ci);
        } catch (error) {
          const cell = loc.sheet.getCell(loc.ri, loc.ci);
          if (cell) {
            storeFormulaValue(cell, errorValue(error instanceof FormulaError ? error.code : "#VALUE!"));
          }
        }
      }
      return;
    }
    for (const sheet of tables) sheet.spills.clear();
    const anchors = this.graphReady ? this.uniqueAnchors.values() : this.findUniqueAnchors(tables);
    for (const { sheet, ri, ci } of anchors) this.evaluator(sheet, tables, visiting).cellValue(ri, ci);
    for (const sheet of tables) {
      this.recalculateSheet(sheet, tables, visiting);
    }
  }

  private findUniqueAnchors(tables: Sheet[]): RecalcOrigin[] {
    const anchors: RecalcOrigin[] = [];
    for (const sheet of tables) {
      sheet.rows.each((ri, row) => {
        if (!row.cells) return;
        for (const [column, cell] of Object.entries(row.cells)) {
          if (isFormula(cell.text) && isUniqueFormula(cell.text!) && !isTextFormat(sheet.cellNumberFormat(cell))) {
            anchors.push({ sheet, ri, ci: Number(column) });
          }
        }
      });
    }
    return anchors;
  }

  private recalculateSheet(sheet: Sheet, tables: Sheet[], visiting: Set<string>): void {
    const evaluator = this.evaluator(sheet, tables, visiting);
    sheet.rows.each((ri, row) => {
      if (!row.cells) {
        return;
      }
      for (const [key, cell] of Object.entries(row.cells)) {
        const numFmt = sheet.cellNumberFormat(cell);
        if (!isFormula(cell.text) || isTextFormat(numFmt)) {
          if (cell.text !== undefined) {
            syncLiteralValue(cell, numFmt);
          } else {
            delete cell.value;
          }
          continue;
        }
        try {
          evaluator.cellValue(ri, Number(key));
        } catch (error) {
          storeFormulaValue(cell, errorValue(error instanceof FormulaError ? error.code : "#VALUE!"));
        }
      }
    });
  }

  private invalidateGraph(): void {
    this.graphReady = false;
    this.dependents.clear();
    this.formulaLocs.clear();
    this.uniqueAnchors.clear();
    this.formulaPrecedents.clear();
    this.rangeWatchers = [];
  }

  private rebuildGraph(sheet: Sheet): void {
    this.invalidateGraph();
    const sheets = this.allTables(sheet);
    for (const sheet of sheets) {
      sheet.rows.each((ri, row) => {
        if (!row.cells) {
          return;
        }
        for (const [key, cell] of Object.entries(row.cells)) {
          if (!isFormula(cell.text) || isTextFormat(sheet.cellNumberFormat(cell))) {
            continue;
          }
          this.bindFormula(sheet, ri, Number(key));
        }
      });
    }
    this.graphReady = true;
  }

  private bindFormula(sheet: Sheet, ri: number, ci: number): void {
    const key = cellEvalKey(sheet, ri, ci);
    this.unbindFormula(key);
    this.uniqueAnchors.delete(key);
    const cell = sheet.rows.getCell(ri, ci);
    const text = cell?.text ?? "";
    if (!isFormula(text) || isTextFormat(sheet.cellNumberFormat(cell))) {
      return;
    }
    const sheets = this.workbook?.sheets ?? [sheet];
    if (isUniqueFormula(text)) this.uniqueAnchors.set(key, { sheet, ri, ci });
    const points: string[] = [];
    const ranges: RangeWatch[] = [];
    const precedents = collectFormulaPrecedents(text, (name, scope) => resolveNamedReference(this.workbook, sheet, name, scope));
    for (const precedent of precedents) {
      const target = resolveDepSheet(sheets, sheet, precedent.sheetName);
      if (!target) {
        continue;
      }
      if (precedent.kind === "point") {
        const point = cellEvalKey(target, precedent.ri, precedent.ci);
        points.push(point);
        let bucket = this.dependents.get(point);
        if (!bucket) {
          bucket = new Set();
          this.dependents.set(point, bucket);
        }
        bucket.add(key);
        continue;
      }
      const watch: RangeWatch = {
        sheet: target,
        sri: precedent.sri,
        sci: precedent.sci,
        eri: precedent.eri,
        eci: precedent.eci,
        formulaKey: key,
      };
      ranges.push(watch);
      this.rangeWatchers.push(watch);
    }
    this.formulaLocs.set(key, { sheet, ri, ci });
    this.formulaPrecedents.set(key, { points, ranges });
  }

  private unbindFormula(key: string): void {
    const prev = this.formulaPrecedents.get(key);
    if (!prev) {
      this.formulaLocs.delete(key);
      return;
    }
    for (const point of prev.points) {
      this.dependents.get(point)?.delete(key);
    }
    if (prev.ranges.length) {
      this.rangeWatchers = this.rangeWatchers.filter((item) => item.formulaKey !== key);
    }
    this.formulaPrecedents.delete(key);
    this.formulaLocs.delete(key);
  }

  private markDirtyFrom(sheet: Sheet, ri: number, ci: number, dirty: Set<string>): void {
    const queue = [cellEvalKey(sheet, ri, ci)];
    while (queue.length) {
      const key = queue.pop()!;
      if (dirty.has(key)) {
        continue;
      }
      dirty.add(key);
      const origin = this.formulaLocs.get(key) ?? { sheet, ri, ci };
      for (const watch of this.rangeWatchers) {
        if (watch.sheet === origin.sheet && origin.ri >= watch.sri && origin.ri <= watch.eri &&
          origin.ci >= watch.sci && origin.ci <= watch.eci) {
          queue.push(watch.formulaKey);
        }
      }
      const next = this.dependents.get(key);
      if (!next) {
        continue;
      }
      for (const item of next) {
        queue.push(item);
      }
    }
  }
}
