import { errorValue, isErrorValue, type FormulaValue } from "./functions";

export const isUniqueFormula = (text: string): boolean => /^=\s*\(*\s*(?:_xlfn\.(?:_xlws\.)?)?unique\s*\(/i.test(text);

export function uniqueMatrix(input: FormulaValue[][], byColumn: boolean, exactlyOnce: boolean): FormulaValue[][] {
  const rows = byColumn ? transpose(input) : input;
  const counts = new Map<string, { row: FormulaValue[]; count: number }>();
  for (const row of rows) {
    const key = JSON.stringify(row.map((cell) => typeof cell === "string" ? cell.toUpperCase() : cell));
    const previous = counts.get(key);
    if (previous) previous.count += 1;
    else counts.set(key, { row, count: 1 });
  }
  const distinct = [...counts.values()].filter(({ count }) => !exactlyOnce || count === 1)
    .map(({ row }) => row.map((cell) => cell ?? 0));
  if (!distinct.length) return [[errorValue("#CALC!")]];
  return byColumn ? transpose(distinct) : distinct;
}

function transpose(rows: FormulaValue[][]): FormulaValue[][] {
  return (rows[0] ?? []).map((_, ci) => rows.map((row) => row[ci]));
}

export function arrayError(values: FormulaValue[][]): boolean {
  return values.length === 1 && values[0].length === 1 && isErrorValue(values[0][0]);
}
