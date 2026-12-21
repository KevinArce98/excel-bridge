import { ExcelReader } from '../reader';
import type { ParsedWorkbook } from '../reader';
import { readImages } from '../reader/images';
import { readNotes } from '../reader/notes';
import { readProtection } from '../reader/protection';
import { readTables } from '../reader/tables';
import { ExcelWriter } from '../writer';
import type { ExcelData, ExcelWriterOptions } from '../writer';
import { rebuildImage } from '../images';
import { note } from '../notes';
import { table } from '../tables';
import { definedNames, pageSetup } from '../setup';
import type { Note, PageSetup, TableDefinition, DefinedNameInput } from '../core/types';
import { isRebuild, ownedBuffer } from './protocol';
import type { CreateRequest, ParseRequest, ReaderPartName, RebuildKind } from './protocol';

export interface TaskResult {
  result: unknown;
  transfer: Transferable[];
}

const READER_HELPERS: Record<ReaderPartName, () => { kind: string }> = {
  images: readImages,
  notes: readNotes,
  tables: readTables,
  protection: readProtection,
};

const readerOptions = (options: Record<string, unknown>): Record<string, unknown> => {
  const decoded = { ...options };
  for (const [name, helper] of Object.entries(READER_HELPERS)) {
    const part = helper();
    if ((options[name] as { kind?: unknown } | undefined)?.kind === part.kind) decoded[name] = part;
  }
  return decoded;
};

const imageBuffers = (workbook: ParsedWorkbook): Transferable[] => {
  const buffers = new Set<ArrayBuffer>();
  for (const sheet of workbook.sheets) {
    for (const entry of sheet.images ?? []) {
      const buffer = ownedBuffer(entry.data);
      if (buffer) buffers.add(buffer);
    }
  }
  return [...buffers];
};

export const parseTask = async ({ input, options }: ParseRequest): Promise<TaskResult> => {
  const reader = new ExcelReader(readerOptions(options));
  const workbook = reader.parseFromBuffer(
    input instanceof Blob ? new Uint8Array(await input.arrayBuffer()) : input
  );
  return { result: workbook, transfer: imageBuffers(workbook) };
};

const rebuildList = <Data>(list: unknown, kind: RebuildKind, make: (data: Data) => unknown) =>
  Array.isArray(list)
    ? list.map(entry => (isRebuild(entry, kind) ? make(entry.data as Data) : entry))
    : list;

const decodeSheet = (sheet: ExcelData): ExcelData => {
  const page: unknown = sheet?.options?.pageSetup;
  return {
    ...sheet,
    images: rebuildList(sheet?.images, 'image', rebuildImage),
    notes: rebuildList(sheet?.notes, 'note', (data: Note) => note(data.cell, data.text, data)),
    tables: rebuildList(sheet?.tables, 'table', (data: TableDefinition) => table(data.range, data)),
    ...(isRebuild(page, 'pageSetup')
      ? { options: { ...sheet.options, pageSetup: pageSetup(page.data as PageSetup) } }
      : {}),
  } as ExcelData;
};

export const createTask = async ({ sheets, options }: CreateRequest): Promise<TaskResult> => {
  const writerOptions = { ...options } as ExcelWriterOptions;
  const names = options.definedNames;
  if (isRebuild(names, 'definedNames')) {
    writerOptions.definedNames = definedNames(names.data as DefinedNameInput[]);
  }
  const bytes = new ExcelWriter(writerOptions).createWorkbookBuffer(
    (sheets as ExcelData[]).map(decodeSheet)
  );
  const buffer = ownedBuffer(bytes);
  return { result: bytes, transfer: buffer ? [buffer] : [] };
};
