import { ExcelBridgeError, invalidInput } from '../core/errors';
import type { ExcelBridgeErrorCode, ReaderLimitName } from '../core/errors';
import type { ExcelReaderOptions } from '../core/reader-limits';
import type { ExcelData, ExcelWriterOptions } from '../writer';

export type WorkerInput = Blob | Uint8Array | ArrayBuffer;

export type RebuildKind = 'image' | 'note' | 'table' | 'pageSetup' | 'definedNames';

export interface Rebuild {
  readonly rebuild: RebuildKind;
  readonly data: unknown;
}

export const READER_PARTS = ['images', 'notes', 'tables', 'protection'] as const;

export type ReaderPartName = (typeof READER_PARTS)[number];

export interface ParseRequest {
  id: number;
  task: 'parse';
  input: WorkerInput;
  options: Record<string, unknown>;
}

export interface CreateRequest {
  id: number;
  task: 'create';
  sheets: unknown[];
  options: Record<string, unknown>;
}

export type WorkerRequest = ParseRequest | CreateRequest;

export interface SerializedError {
  name: string;
  message: string;
  code?: ExcelBridgeErrorCode;
  limit?: ReaderLimitName;
}

export type WorkerResponse =
  | { id: number; result: unknown }
  | { id: number; error: SerializedError };

export const isRebuild = (value: unknown, kind: RebuildKind): value is Rebuild =>
  typeof value === 'object' && value !== null && (value as Rebuild).rebuild === kind;

const rebuild = (kind: RebuildKind, data: unknown): Rebuild => ({ rebuild: kind, data });

const madeBy = (value: unknown, key: string): value is Record<string, unknown> =>
  typeof value === 'object' &&
  value !== null &&
  typeof (value as Record<string, unknown>)[key] === 'object';

const encodeImage = (entry: unknown): unknown => {
  if (!madeBy(entry, 'drawingPackage')) return entry;
  const { extension, contentType, data, anchor } = entry;
  return rebuild('image', { extension, contentType, data, anchor });
};

const encodeNote = (entry: unknown): unknown =>
  madeBy(entry, 'notesPackage') ? rebuild('note', entry.note) : entry;

const encodeTable = (entry: unknown): unknown =>
  madeBy(entry, 'tablePackage') ? rebuild('table', entry.table) : entry;

export const encodeReaderOptions = (options: ExcelReaderOptions): Record<string, unknown> => {
  const encoded: Record<string, unknown> = { ...options };
  for (const name of READER_PARTS) {
    if (options[name] !== undefined) {
      encoded[name] = { kind: (options[name] as { kind?: unknown } | null)?.kind };
    }
  }
  return encoded;
};

export const encodeSheets = (sheets: ExcelData[]): unknown[] => {
  if (!Array.isArray(sheets)) throw invalidInput('sheets must be an array of sheets');
  return sheets.map(sheet => {
    const { images, notes, tables, options } = sheet ?? {};
    const pageSetup = options?.pageSetup;
    return {
      ...sheet,
      ...(Array.isArray(images) ? { images: images.map(encodeImage) } : {}),
      ...(Array.isArray(notes) ? { notes: notes.map(encodeNote) } : {}),
      ...(Array.isArray(tables) ? { tables: tables.map(encodeTable) } : {}),
      ...(pageSetup?.kind === 'pageSetup'
        ? { options: { ...options, pageSetup: rebuild('pageSetup', pageSetup.setup) } }
        : {}),
    };
  });
};

export const encodeWriterOptions = (options: ExcelWriterOptions): Record<string, unknown> => {
  if (options.transform !== undefined) {
    throw invalidInput('transform cannot run in a worker: use ExcelWriter on this thread');
  }
  const definedNames = options.definedNames;
  return {
    ...options,
    ...(definedNames?.kind === 'definedNames'
      ? { definedNames: rebuild('definedNames', definedNames.names) }
      : {}),
  };
};

export const serializeError = (error: unknown): SerializedError => {
  const {
    name = 'Error',
    message = String(error),
    code,
    limit,
  } = (error ?? {}) as Partial<ExcelBridgeError & { message: string }>;
  return {
    name,
    message,
    ...(code === undefined ? {} : { code }),
    ...(limit === undefined ? {} : { limit }),
  };
};

export const restoreError = ({ name, message, code, limit }: SerializedError): Error => {
  if (name === 'ExcelBridgeError' && code) {
    return new ExcelBridgeError(code, message, limit ? { limit } : undefined);
  }
  const error = new Error(message);
  error.name = name;
  return error;
};

export const ownedBuffer = (bytes: Uint8Array): ArrayBuffer | undefined =>
  bytes.buffer instanceof ArrayBuffer &&
  bytes.byteOffset === 0 &&
  bytes.byteLength === bytes.buffer.byteLength
    ? bytes.buffer
    : undefined;
