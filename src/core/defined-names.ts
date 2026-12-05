import { invalidInput } from './errors';
import type { DefinedName } from './xml-templates';
import type { DefinedNameInput } from './types';

const NAME_PATTERN = /^[A-Za-z_\\][A-Za-z0-9_.\\?]*$/;
const CELL_REFERENCE_LIKE = /^(?:[A-Za-z]{1,3}\d+|[Rr]\d*[Cc]\d*|[RrCc])$/;
const MAX_NAME_LENGTH = 255;
const RESERVED_PREFIX = '_xlnm.';

export const userDefinedNames = (
  names: DefinedNameInput[] = [],
  sheetNames: string[]
): DefinedName[] => {
  const seen = new Set<string>();

  return names.map(({ name, refersTo, sheet, hidden }) => {
    const valid =
      typeof name === 'string' &&
      name.length <= MAX_NAME_LENGTH &&
      NAME_PATTERN.test(name) &&
      !CELL_REFERENCE_LIKE.test(name) &&
      !name.toLowerCase().startsWith(RESERVED_PREFIX.toLowerCase());
    if (!valid) {
      throw invalidInput(
        `Invalid defined name "${String(name)}": start with a letter, _ or \\, use letters, digits, _ . \\ or ?, and do not look like a cell reference`
      );
    }

    const localSheetId = sheet === undefined ? undefined : sheetNames.indexOf(sheet);
    if (localSheetId === -1) {
      throw invalidInput(`Defined name "${name}" refers to sheet "${sheet}", which does not exist`);
    }

    const scopeKey = `${localSheetId ?? ''}|${name.toLowerCase()}`;
    if (seen.has(scopeKey)) throw invalidInput(`Defined name "${name}" is defined twice`);
    seen.add(scopeKey);

    const value = String(refersTo ?? '').replace(/^=/, '');
    if (!value) throw invalidInput(`Defined name "${name}" needs refersTo`);

    return {
      name,
      value,
      ...(localSheetId !== undefined ? { localSheetId } : {}),
      ...(hidden ? { hidden: true } : {}),
    };
  });
};
