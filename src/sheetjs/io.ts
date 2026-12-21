import { ExcelBridgeError, invalidInput } from '../core/errors';
import { downloadBytes, downloadXlsx } from '../delivery/download';
import { parseExcel } from '../reader';
import { parseXls } from '../xls';
import { XLS_CONTENT_TYPE, createXlsBuffer } from '../xls/write';
import type { ParsedWorkbook } from '../reader';
import { ExcelWriter } from '../writer';
import { csvToSheet } from './csv';
import { sheet_to_csv } from './export';
import { parsedToSheetJs } from './from-parsed';
import { sheetJsToExcelData } from './to-excel-data';
import type { BookType, ParsingOptions, WorkBook, WritingOptions } from './types';

export interface FileSystemLike {
  readFileSync(path: string): Uint8Array;
  writeFileSync(path: string, data: Uint8Array | string): void;
}

interface BufferLike {
  from(data: Uint8Array): Uint8Array;
}

export type ReadInput = ArrayBuffer | ArrayBufferView | string | ArrayLike<number>;

const CFB_SIGNATURE = [0xd0, 0xcf, 0x11, 0xe0];
const ZIP_SIGNATURE = [0x50, 0x4b];
const MAX_ZIP_VERSION_BYTE = 0x09;
const BOM = '\ufeff';
const CHUNK = 0x8000;

let customFileSystem: FileSystemLike | undefined;

export const set_fs = (fileSystem: FileSystemLike): void => {
  customFileSystem = fileSystem;
};

export const set_cptable = (_table: unknown): void => undefined;

const runtime = globalThis as {
  process?: { getBuiltinModule?: (id: string) => unknown };
  Buffer?: BufferLike;
};

const fileSystem = (): FileSystemLike | undefined =>
  customFileSystem ??
  (runtime.process?.getBuiltinModule?.('node:fs') as FileSystemLike | undefined);

const startsWith = (bytes: Uint8Array, signature: number[]): boolean =>
  signature.every((byte, index) => bytes[index] === byte);

const binaryToBytes = (text: string): Uint8Array => {
  const bytes = new Uint8Array(text.length);
  for (let index = 0; index < text.length; index++) bytes[index] = text.charCodeAt(index) & 0xff;
  return bytes;
};

const bytesToBinary = (bytes: Uint8Array): string => {
  let text = '';
  for (let index = 0; index < bytes.length; index += CHUNK) {
    text += String.fromCharCode(...bytes.subarray(index, index + CHUNK));
  }
  return text;
};

const decodeBase64 = (text: string): string => {
  try {
    return atob(text.replace(/^data:[^,]*,/, '').replace(/\s+/g, ''));
  } catch (error) {
    throw new ExcelBridgeError(
      'INVALID_INPUT',
      'read expects base64 text by default: pass { type: "string" } for CSV text or { type: "binary" } for a binary string',
      { cause: error }
    );
  }
};

const bytesOf = (data: ReadInput, type: ParsingOptions['type']): Uint8Array | string => {
  if (typeof data === 'string') {
    if (type === 'string') return data;
    if (type === 'binary') return binaryToBytes(data);
    if (type === 'file') {
      const system = fileSystem();
      if (!system)
        throw new ExcelBridgeError('UNSUPPORTED', 'Reading a file by path needs Node.js');
      return system.readFileSync(data);
    }
    return binaryToBytes(decodeBase64(data));
  }
  if (data instanceof ArrayBuffer) return new Uint8Array(data);
  if (ArrayBuffer.isView(data))
    return new Uint8Array(data.buffer, data.byteOffset, data.byteLength);
  if (data && typeof data === 'object' && typeof data.length === 'number')
    return Uint8Array.from(data);
  throw invalidInput('read expects a Uint8Array, an ArrayBuffer, an array of bytes or a string');
};

const decodeText = (bytes: Uint8Array): string => {
  if (bytes[0] === 0xff && bytes[1] === 0xfe)
    return new TextDecoder('utf-16le').decode(bytes.subarray(2));
  if (bytes[0] === 0xfe && bytes[1] === 0xff)
    return new TextDecoder('utf-16be').decode(bytes.subarray(2));
  return new TextDecoder().decode(bytes);
};

const textToWorkbook = (text: string, options: ParsingOptions): WorkBook => {
  const content = text.charCodeAt(0) === 0xfeff ? text.slice(1) : text;
  if (content.trimStart().startsWith('<')) {
    throw new ExcelBridgeError(
      'UNSUPPORTED',
      'excel-bridge/sheetjs reads .xlsx, .xls and CSV; HTML and XML spreadsheets are not supported'
    );
  }
  if (options.bookSheets) return { SheetNames: ['Sheet1'] } as WorkBook;
  return { SheetNames: ['Sheet1'], Sheets: { Sheet1: csvToSheet(content, options) } };
};

const readParsed = (bytes: Uint8Array, options: ParsingOptions): ParsedWorkbook => {
  const { maxCells, maxPartBytes, maxTotalBytes, maxSheets } = options;
  return parseExcel(bytes, { maxCells, maxPartBytes, maxTotalBytes, maxSheets });
};

export function read(data: ReadInput, options: ParsingOptions = {}): WorkBook {
  const input = bytesOf(data, options.type);
  if (typeof input === 'string') return textToWorkbook(input, options);
  if (startsWith(input, CFB_SIGNATURE)) {
    const { maxCells, maxPartBytes, maxTotalBytes, maxSheets } = options;
    return parsedToSheetJs(
      parseXls(input, { maxCells, maxPartBytes, maxTotalBytes, maxSheets }),
      options
    );
  }
  if (
    startsWith(input, ZIP_SIGNATURE) &&
    input[2] < MAX_ZIP_VERSION_BYTE &&
    input[3] < MAX_ZIP_VERSION_BYTE
  ) {
    return parsedToSheetJs(readParsed(input, options), options);
  }
  return textToWorkbook(decodeText(input), options);
}

export function readFile(filename: string, options: ParsingOptions = {}): WorkBook {
  const system = fileSystem();
  if (!system) {
    throw new ExcelBridgeError(
      'UNSUPPORTED',
      'readFile needs Node.js; in the browser call read(await file.arrayBuffer())'
    );
  }
  return read(system.readFileSync(filename), { ...options, type: 'buffer' });
}

const toBuffer = (bytes: Uint8Array): Uint8Array => runtime.Buffer?.from(bytes) ?? bytes;

const encodeBytes = (bytes: Uint8Array, type: WritingOptions['type']): unknown => {
  switch (type) {
    case 'array':
      return bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);
    case 'buffer':
    case 'file':
      return toBuffer(bytes);
    case 'base64':
      return btoa(bytesToBinary(bytes));
    case 'binary':
      return bytesToBinary(bytes);
    default:
      throw invalidInput(`Unrecognized type ${String(type)}: use array, buffer, base64 or binary`);
  }
};

const sheetNameFor = (workbook: WorkBook, sheet: WritingOptions['sheet']): string => {
  const index =
    typeof sheet === 'number'
      ? sheet
      : sheet === undefined
        ? 0
        : workbook.SheetNames.indexOf(sheet);
  const name = workbook.SheetNames?.[index];
  if (name === undefined) throw invalidInput(`Sheet not found: ${String(sheet)}`);
  return name;
};

const SUPPORTED_BOOK_TYPES: readonly string[] = ['xlsx', 'xls', 'biff8', 'csv'];

const isLegacyBookType = (bookType: BookType): boolean =>
  bookType === 'xls' || bookType === 'biff8';

const checkedBookType = (bookType: string | undefined): BookType => {
  const type = bookType ?? 'xlsx';
  if (!SUPPORTED_BOOK_TYPES.includes(type)) {
    throw new ExcelBridgeError(
      'UNSUPPORTED',
      `bookType "${type}" is not supported by excel-bridge/sheetjs: use "xlsx", "xls", "biff8" or "csv"`
    );
  }
  return type as BookType;
};

export function write(workbook: WorkBook, options: WritingOptions & { type: 'array' }): ArrayBuffer;
export function write(
  workbook: WorkBook,
  options: WritingOptions & { type: 'base64' | 'binary' | 'string' }
): string;
export function write(workbook: WorkBook, options: WritingOptions & { type: 'buffer' }): Uint8Array;
export function write(workbook: WorkBook, options: WritingOptions): any;
export function write(workbook: WorkBook, options: WritingOptions): unknown {
  const bookType = checkedBookType(options?.bookType);
  const type = options?.type;
  if (bookType === 'csv') {
    const csv = sheet_to_csv(workbook.Sheets[sheetNameFor(workbook, options.sheet)], options);
    if (type === 'string') return csv;
    return encodeBytes(new TextEncoder().encode(BOM + csv), type);
  }
  if (type === 'string') throw invalidInput(`'string' output type invalid for '${bookType}' files`);
  const { sheets, options: writerOptions } = sheetJsToExcelData(workbook, options);
  if (isLegacyBookType(bookType)) {
    return encodeBytes(createXlsBuffer(sheets, { definedNames: writerOptions.definedNames }), type);
  }
  return encodeBytes(new ExcelWriter(writerOptions).createWorkbookBuffer(sheets), type);
}

export const writeXLSX = ((workbook: WorkBook, options: WritingOptions) =>
  write(workbook, { ...options, bookType: 'xlsx' })) as typeof write;

const bookTypeOf = (filename: string): string | undefined => {
  const extension = filename.slice(filename.lastIndexOf('.')).toLowerCase();
  return /^\.[a-z]+$/.test(extension) ? extension.slice(1) : undefined;
};

export function writeFile(
  workbook: WorkBook,
  filename: string,
  options: WritingOptions = {}
): void {
  const bookType = checkedBookType(options.bookType ?? bookTypeOf(filename));
  const bytes = write(workbook, { ...options, bookType, type: 'buffer' });
  const system = fileSystem();
  if (system) system.writeFileSync(filename, bytes);
  else if (bookType === 'csv')
    downloadBytes(bytes, filename, 'text/csv;charset=utf-8', 'writeFile');
  else if (isLegacyBookType(bookType))
    downloadBytes(bytes, filename, XLS_CONTENT_TYPE, 'writeFile');
  else downloadXlsx(bytes, filename);
}

export const writeFileXLSX = (
  workbook: WorkBook,
  filename: string,
  options: WritingOptions = {}
): void => writeFile(workbook, filename, { ...options, bookType: 'xlsx' });
