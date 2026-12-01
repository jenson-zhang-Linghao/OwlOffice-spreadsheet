export const WORKBOOK_PROTECTION_ATTRIBUTES = [
  "lockStructure", "lockWindows", "lockRevision",
  "workbookPassword", "workbookAlgorithmName", "workbookHashValue", "workbookSaltValue", "workbookSpinCount",
  "revisionsPassword", "revisionsAlgorithmName", "revisionsHashValue", "revisionsSaltValue", "revisionsSpinCount",
] as const;

export type WorkbookProtection = Partial<Record<typeof WORKBOOK_PROTECTION_ATTRIBUTES[number], string>>;

export function readWorkbookProtection(value: unknown): WorkbookProtection {
  const protection: WorkbookProtection = {};
  if (!value || typeof value !== "object") return protection;
  const attrs = value as Record<string, unknown>;
  for (const name of WORKBOOK_PROTECTION_ATTRIBUTES) {
    if (typeof attrs[name] === "string") protection[name] = attrs[name];
  }
  return protection;
}
