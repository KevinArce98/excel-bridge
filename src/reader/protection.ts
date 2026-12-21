import {
  ALLOWED_BY_DEFAULT,
  HASH_FIELDS,
  SHEET_PERMISSIONS,
  UNPROTECTED_WHEN_ABSENT,
  hashAttributeName,
} from '../core/protection';
import type { PasswordHash, SheetProtection, WorkbookProtection } from '../core/types';
import { isFlag } from './sheet-parts';
import type { XmlTree } from './xml';

export interface ReadProtectionPart {
  readonly kind: 'readProtection';
  readonly sheet: (element: unknown) => SheetProtection | undefined;
  readonly workbook: (element: unknown) => WorkbookProtection | undefined;
}

const passwordHashOf = (element: XmlTree, prefix: string): string | PasswordHash | undefined => {
  const legacy = element[hashAttributeName('password', prefix)];
  if (/^[0-9A-Fa-f]{1,4}$/.test(String(legacy)))
    return String(legacy).toUpperCase().padStart(4, '0');
  const [algorithmName, hashValue, saltValue, spinCount] = HASH_FIELDS.map(
    field => element[hashAttributeName(field, prefix)]
  );
  return [algorithmName, hashValue, saltValue].every(value => typeof value === 'string' && value) &&
    Number.isInteger(Number(spinCount)) &&
    Number(spinCount) >= 0
    ? { algorithmName, hashValue, saltValue, spinCount: Number(spinCount) }
    : undefined;
};

const readWorkbookProtection = (element: unknown): WorkbookProtection | undefined => {
  if (!element || typeof element !== 'object') return undefined;
  const attributes = element as XmlTree;
  const passwordHash = passwordHashOf(attributes, 'workbook');
  const lockStructure = isFlag(attributes.lockStructure);
  const lockWindows = isFlag(attributes.lockWindows);
  if (!passwordHash && !lockStructure && !lockWindows) return undefined;
  return {
    ...(passwordHash ? { passwordHash } : {}),
    ...(lockStructure ? {} : { lockStructure }),
    ...(lockWindows ? { lockWindows } : {}),
  };
};

const readSheetProtection = (element: unknown): SheetProtection | undefined => {
  if (!element || typeof element !== 'object' || !isFlag((element as XmlTree).sheet)) {
    return undefined;
  }
  const attributes = element as XmlTree;
  const passwordHash = passwordHashOf(attributes, '');
  const protection: SheetProtection = passwordHash ? { passwordHash } : {};
  for (const permission of SHEET_PERMISSIONS) {
    const value = attributes[permission];
    const locked = value === undefined ? !UNPROTECTED_WHEN_ABSENT.has(permission) : isFlag(value);
    if (locked === ALLOWED_BY_DEFAULT.has(permission)) protection[permission] = !locked;
  }
  return protection;
};

export const readProtection = (): ReadProtectionPart => ({
  kind: 'readProtection',
  sheet: readSheetProtection,
  workbook: readWorkbookProtection,
});
