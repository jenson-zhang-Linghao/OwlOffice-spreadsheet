export function isSpillFunction(name: string): boolean {
  return name === "UNIQUE" || name === "SEQUENCE";
}

export function isSpillFormula(text: string): boolean {
  return /^=\s*\(*\s*(?:_xlfn\.(?:_xlws\.)?)?(?:UNIQUE|SEQUENCE)\s*\(/i.test(text);
}
