export const SHEET_PERMISSIONS = [
  'objects',
  'scenarios',
  'formatCells',
  'formatColumns',
  'formatRows',
  'insertColumns',
  'insertRows',
  'insertHyperlinks',
  'deleteColumns',
  'deleteRows',
  'selectLockedCells',
  'sort',
  'autoFilter',
  'pivotTables',
  'selectUnlockedCells',
] as const;

export const ALLOWED_BY_DEFAULT: ReadonlySet<string> = new Set([
  'selectLockedCells',
  'selectUnlockedCells',
]);

export const UNPROTECTED_WHEN_ABSENT: ReadonlySet<string> = new Set([
  'objects',
  'scenarios',
  'selectLockedCells',
  'selectUnlockedCells',
]);

export const WORKBOOK_LOCKS = ['lockStructure', 'lockWindows'] as const;

export const HASH_FIELDS = ['algorithmName', 'hashValue', 'saltValue', 'spinCount'] as const;

export const hashAttributeName = (field: string, prefix: string): string =>
  prefix ? `${prefix}${field[0].toUpperCase()}${field.slice(1)}` : field;
