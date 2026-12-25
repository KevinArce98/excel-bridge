import { ExcelBridgeError } from '../core/errors';

export const LOCAL_HEADER = 0x04034b50;
export const DATA_DESCRIPTOR = 0x08074b50;
export const DIRECTORY_ENTRY = 0x02014b50;
export const END_OF_DIRECTORY = 0x06054b50;

export const LOCAL_HEADER_BYTES = 30;
export const DIRECTORY_ENTRY_BYTES = 46;
export const END_RECORD_BYTES = 22;

export const STORED = 0;
export const DEFLATED = 8;

export const ENCRYPTED_FLAG = 0x0001;
export const DATA_DESCRIPTOR_FLAG = 0x0008;
export const UTF8_NAME_FLAG = 0x0800;

export const ZIP64_MARKER = 0xffffffff;

export const invalidZip = (detail: string): ExcelBridgeError =>
  new ExcelBridgeError('INVALID_FILE', `Invalid Excel file: ${detail}`);

export const unknownMethod = (name: string, method: number): string =>
  `ZIP entry ${name} uses compression method ${method}`;
