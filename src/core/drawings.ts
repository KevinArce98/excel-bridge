import { invalidInput } from './errors';
import type { AutoFilter, CellValue, Note, TableDefinition } from './types';

export interface PreparedAttachment {
  readonly parts: ReadonlyArray<readonly [string, string | Uint8Array]>;
  readonly defaults?: ReadonlyArray<readonly [string, string]>;
  readonly overrides: ReadonlyArray<readonly [string, string]>;
  readonly relationships: ReadonlyArray<readonly [type: string, target: string]>;
  readonly sheetXml: (relationshipIds: string[]) => string;
  readonly data?: CellValue[][];
}

export interface PackageCounters {
  readonly counts: Record<string, number>;
  readonly names: Set<string>;
}

export interface AttachmentSheet {
  readonly data?: CellValue[][];
  readonly mergeCells?: string[];
  readonly options?: { readonly autoFilter?: AutoFilter };
  readonly images?: readonly SheetImage[];
  readonly notes?: readonly SheetNote[];
  readonly tables?: readonly SheetTable[];
}

export interface AttachmentPackage<Item> {
  readonly prepare: (
    items: readonly Item[],
    counters: PackageCounters,
    sheet: AttachmentSheet
  ) => PreparedAttachment;
}

export interface SheetImage {
  readonly extension: 'png' | 'jpeg' | 'gif';
  readonly contentType: string;
  readonly data: Uint8Array;
  readonly anchorXml: (pictureId: number, relationshipId: string) => string;
  readonly drawingPackage: AttachmentPackage<SheetImage>;
}

export interface SheetNote {
  readonly note: Readonly<Note>;
  readonly notesPackage: AttachmentPackage<SheetNote>;
}

export interface SheetTable {
  readonly table: Readonly<TableDefinition>;
  readonly tablePackage: AttachmentPackage<SheetTable>;
}

const ATTACHMENT_LISTS = [
  ['images', 'drawingPackage', 'image'],
  ['notes', 'notesPackage', 'note'],
  ['tables', 'tablePackage', 'table'],
] as const;

export const NOTE_SIZE = { width: 144, height: 79 } as const;

export const MAX_NOTE_PIXELS = 4000;

export const newPackageCounters = (): PackageCounters => ({ counts: {}, names: new Set() });

export const nextNumber = (counters: PackageCounters, kind: string, step = 1): number =>
  (counters.counts[kind] = (counters.counts[kind] ?? 0) + step);

export const prepareAttachments = (
  counters: PackageCounters,
  sheet: AttachmentSheet
): PreparedAttachment[] =>
  ATTACHMENT_LISTS.flatMap(([list, key, helper]) => {
    const items = sheet[list] as ReadonlyArray<Record<string, unknown> | undefined> | undefined;
    if (!items || items.length === 0) return [];
    const attachmentPackage = items[0]?.[key] as AttachmentPackage<unknown> | undefined;
    if (!attachmentPackage || items.some(item => item?.[key] !== attachmentPackage)) {
      throw invalidInput(`Create each entry of ${list} with ${helper}()`);
    }
    return [attachmentPackage.prepare(items, counters, sheet)];
  });

export const attachmentContentTypes = (sheets: PreparedAttachment[][]): string => {
  const defaults = new Map<string, string>();
  let overrides = '';
  for (const attachment of sheets.flat()) {
    attachment.defaults?.forEach(([extension, contentType]) =>
      defaults.set(extension, contentType)
    );
    for (const [path, contentType] of attachment.overrides) {
      overrides += `\n  <Override PartName="/${path}" ContentType="${contentType}"/>`;
    }
  }
  let xml = '';
  defaults.forEach((contentType, extension) => {
    xml += `\n  <Default Extension="${extension}" ContentType="${contentType}"/>`;
  });
  return xml + overrides;
};
