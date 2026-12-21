import { invalidInput } from '../core/errors';
import { escapeXmlAttr } from '../core/xml-escape';
import type { SheetProtectionPart, WorkbookProtectionPart } from '../core/parts';
import type { PasswordHash, SheetProtection, WorkbookProtection } from '../core/types';
import {
  ALLOWED_BY_DEFAULT,
  HASH_FIELDS,
  SHEET_PERMISSIONS,
  UNPROTECTED_WHEN_ABSENT,
  WORKBOOK_LOCKS,
  hashAttributeName,
} from '../core/protection';

export type { SheetProtectionPart, WorkbookProtectionPart } from '../core/parts';

const PRINTABLE_ASCII_PASSWORD = /^[\x20-\x7E]{1,255}$/;
const LEGACY_HASH = /^[0-9A-F]{4}$/;

const rotateLeft15 = (value: number): number => ((value >> 14) & 1) | ((value << 1) & 0x7fff);

export const legacyPasswordHash = (password: string): string => {
  let hash = 0;
  for (let index = password.length - 1; index >= 0; index--) {
    hash = rotateLeft15(hash) ^ password.charCodeAt(index);
  }
  return (rotateLeft15(hash) ^ password.length ^ 0xce4b)
    .toString(16)
    .toUpperCase()
    .padStart(4, '0');
};

const checkKeys = (label: string, value: object, known: readonly string[]): void => {
  if (typeof value !== 'object' || value === null) {
    throw invalidInput(`Pass ${label} options as an object`);
  }
  const unknown = Object.keys(value).filter(key => !known.includes(key));
  if (unknown.length > 0) {
    throw invalidInput(`Unknown ${label} option "${unknown[0]}": use ${known.join(', ')}`);
  }
};

const checkFlag = (label: string, name: string, value: unknown): boolean | undefined => {
  if (value !== undefined && typeof value !== 'boolean') {
    throw invalidInput(`${label} ${name} must be true or false`);
  }
  return value;
};

const resolveHash = (
  label: string,
  { password, passwordHash }: Pick<SheetProtection, 'password' | 'passwordHash'>
): string | PasswordHash | undefined => {
  if (password !== undefined) {
    if (passwordHash !== undefined) {
      throw invalidInput(`${label} takes password or passwordHash, not both`);
    }
    if (typeof password !== 'string' || !PRINTABLE_ASCII_PASSWORD.test(password)) {
      throw invalidInput(`${label} password must be 1 to 255 printable ASCII characters`);
    }
    return legacyPasswordHash(password);
  }
  if (passwordHash === undefined) return undefined;
  if (typeof passwordHash === 'string') {
    const hash = passwordHash.toUpperCase();
    if (!LEGACY_HASH.test(hash)) {
      throw invalidInput(`${label} passwordHash "${passwordHash}" must be 4 hexadecimal digits`);
    }
    return hash;
  }
  const { algorithmName, hashValue, saltValue, spinCount } = (passwordHash ??
    {}) as Partial<PasswordHash>;
  const valid =
    [algorithmName, hashValue, saltValue].every(field => typeof field === 'string' && field) &&
    Number.isInteger(spinCount) &&
    (spinCount as number) >= 0;
  if (!valid) {
    throw invalidInput(
      `${label} passwordHash needs a string algorithmName, hashValue and saltValue and a whole spinCount`
    );
  }
  return { algorithmName, hashValue, saltValue, spinCount } as PasswordHash;
};

const hashAttributes = (hash: string | PasswordHash | undefined, prefix: string): string => {
  if (hash === undefined) return '';
  if (typeof hash === 'string') return ` ${hashAttributeName('password', prefix)}="${hash}"`;
  return HASH_FIELDS.map(
    field => ` ${hashAttributeName(field, prefix)}="${escapeXmlAttr(String(hash[field]))}"`
  ).join('');
};

export const sheetProtection = (protection: SheetProtection = {}): SheetProtectionPart => {
  const label = 'Sheet protection';
  checkKeys('sheet protection', protection, ['password', 'passwordHash', ...SHEET_PERMISSIONS]);
  const hash = resolveHash(label, protection);
  const stored: SheetProtection = hash === undefined ? {} : { passwordHash: hash };
  let attributes = '';
  for (const permission of SHEET_PERMISSIONS) {
    const allowed = checkFlag(label, permission, protection[permission]);
    if (allowed !== undefined) stored[permission] = allowed;
    const locked = !(allowed ?? ALLOWED_BY_DEFAULT.has(permission));
    if (locked === UNPROTECTED_WHEN_ABSENT.has(permission)) {
      attributes += ` ${permission}="${locked ? 1 : 0}"`;
    }
  }
  return {
    kind: 'sheetProtection',
    protection: stored,
    xml: `\n  <sheetProtection${hashAttributes(hash, '')} sheet="1"${attributes}/>`,
  };
};

export const workbookProtection = (protection: WorkbookProtection = {}): WorkbookProtectionPart => {
  const label = 'Workbook protection';
  checkKeys('workbook protection', protection, ['password', 'passwordHash', ...WORKBOOK_LOCKS]);
  const hash = resolveHash(label, protection);
  const stored: WorkbookProtection = hash === undefined ? {} : { passwordHash: hash };
  let attributes = '';
  for (const lock of WORKBOOK_LOCKS) {
    const value = checkFlag(label, lock, protection[lock]);
    if (value !== undefined) stored[lock] = value;
    if (value ?? lock === 'lockStructure') attributes += ` ${lock}="1"`;
  }
  return {
    kind: 'workbookProtection',
    protection: stored,
    xml: `\n  <workbookProtection${hashAttributes(hash, 'workbook')}${attributes}/>`,
  };
};
