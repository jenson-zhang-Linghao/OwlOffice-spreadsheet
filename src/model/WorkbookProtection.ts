export const WORKBOOK_PROTECTION_ATTRIBUTES = [
  "lockStructure", "lockWindows", "lockRevision",
  "workbookPassword", "workbookAlgorithmName", "workbookHashValue", "workbookSaltValue", "workbookSpinCount",
  "revisionsPassword", "revisionsAlgorithmName", "revisionsHashValue", "revisionsSaltValue", "revisionsSpinCount",
] as const;

export type WorkbookProtection = Partial<Record<typeof WORKBOOK_PROTECTION_ATTRIBUTES[number], string>>;

const SHEET_PROTECTION_ATTRIBUTES = [
  "sheet", "objects", "scenarios", "formatCells", "formatColumns", "formatRows", "insertColumns", "insertRows",
  "insertHyperlinks", "deleteColumns", "deleteRows", "selectLockedCells", "sort", "autoFilter", "pivotTables",
  "selectUnlockedCells", "password", "algorithmName", "hashValue", "saltValue", "spinCount",
] as const;

const FILE_SHARING_ATTRIBUTES = [
  "readOnlyRecommended", "userName", "reservationPassword", "algorithmName", "hashValue", "saltValue", "spinCount",
] as const;

export type SheetProtection = Partial<Record<typeof SHEET_PROTECTION_ATTRIBUTES[number], string>>;
export type FileSharing = Partial<Record<typeof FILE_SHARING_ATTRIBUTES[number], string>>;

export function readWorkbookProtection(value: unknown): WorkbookProtection {
  return readAttributes(value, WORKBOOK_PROTECTION_ATTRIBUTES);
}

export function readSheetProtection(value: unknown): SheetProtection {
  return readAttributes(value, SHEET_PROTECTION_ATTRIBUTES);
}

export function readFileSharing(value: unknown): FileSharing {
  return readAttributes(value, FILE_SHARING_ATTRIBUTES);
}

function readAttributes<Key extends string>(value: unknown, names: readonly Key[]): Partial<Record<Key, string>> {
  const result: Partial<Record<Key, string>> = {};
  if (!value || typeof value !== "object") return result;
  const attrs = value as Record<string, unknown>;
  for (const name of names) {
    if (typeof attrs[name] === "string") result[name] = attrs[name];
  }
  return result;
}
