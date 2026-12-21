import { ExcelBridgeError } from '../core/errors';
import type { ReaderLimitOptions } from '../core/reader-limits';
import { loadCarriedPackage } from './carry';
import type { CarriedPackage } from './carry';
import { dropModeledPivotTables, renameCarried, shiftCarried } from './carry-edit';
import { applyCarriedPackage, hasMacros, keepsDrawing } from './carry-save';
import type { WorkbookSheet } from './model';
import type { CarryModel, WorkbookUnknownPartsPart } from './parts';

const loadCarried = (
  bytes: Uint8Array,
  options: ReaderLimitOptions,
  model: CarryModel,
  sheets: WorkbookSheet[]
): CarriedPackage | undefined => {
  let carried: CarriedPackage;
  try {
    carried = loadCarriedPackage(bytes, options, model);
  } catch (error) {
    if (error instanceof ExcelBridgeError && error.code === 'LIMIT_EXCEEDED') throw error;
    return undefined;
  }
  for (const sheet of sheets) sheet.carried = carried.sheets.get(sheet.name);
  dropModeledPivotTables(sheets);
  return carried;
};

export const workbookUnknownParts = (): WorkbookUnknownPartsPart => ({
  kind: 'workbookUnknownParts',
  load: loadCarried,
  shift: shiftCarried,
  rename: renameCarried,
  apply: applyCarriedPackage,
  keepsDrawing,
  hasMacros,
});
