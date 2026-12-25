import { unzip } from '../zip/unzip';
import { zip } from '../zip/zip';
import type { ZipFiles } from '../zip/zip';
import { decodeUtf8, encodeUtf8 } from './bytes';
import { XLSX_CONTENT_TYPE } from './constants';
import { ExcelBridgeError, limitExceeded } from './errors';

export interface PartBudget {
  maxPartBytes: number;
  maxTotalBytes: number;
  total: number;
}

export interface ExcelFiles {
  [path: string]: string;
}

export type PackageParts = Record<string, string | Uint8Array>;

export const createExcelBuffer = (files: PackageParts): Uint8Array => {
  const parts: ZipFiles = {};

  for (const [path, content] of Object.entries(files)) {
    const cleanPath = path.startsWith('/') ? path.slice(1) : path;
    parts[cleanPath] = typeof content === 'string' ? encodeUtf8(content) : { stored: content };
  }

  return zip(parts);
};

export const createExcelBlob = (files: PackageParts): Blob => {
  if (typeof Blob === 'undefined') {
    throw new ExcelBridgeError(
      'UNSUPPORTED',
      'Blob is not available in this environment. Use createExcelBuffer() for Node.js.'
    );
  }
  return new Blob([createExcelBuffer(files) as BlobPart], { type: XLSX_CONTENT_TYPE });
};

export const takeFromBudget = (budget: PartBudget, name: string, size: number): void => {
  if (size > budget.maxPartBytes) {
    throw limitExceeded(
      'maxPartBytes',
      budget.maxPartBytes,
      `Part "${name}" inflates to ${size} bytes`
    );
  }
  budget.total += size;
  if (budget.total > budget.maxTotalBytes) {
    throw limitExceeded(
      'maxTotalBytes',
      budget.maxTotalBytes,
      `The workbook inflates to ${budget.total} bytes`
    );
  }
};

export const extractBinaryParts = (
  buffer: Uint8Array,
  select?: (path: string) => boolean,
  budget?: PartBudget
): Record<string, Uint8Array> =>
  unzip(buffer, ({ name, size }) => {
    if (select && !select(name)) return false;
    if (budget) takeFromBudget(budget, name, size);
    return true;
  });

export const extractParts = (
  buffer: Uint8Array,
  select?: (path: string) => boolean,
  budget?: PartBudget
): ExcelFiles => {
  const files: ExcelFiles = {};
  for (const [path, content] of Object.entries(extractBinaryParts(buffer, select, budget))) {
    files[path] = decodeUtf8(content);
  }
  return files;
};

export const validateExcelStructure = (
  files: ExcelFiles,
  sheetPaths: Array<string | undefined>
): boolean => {
  const requiredFiles = ['[Content_Types].xml', '_rels/.rels', 'xl/workbook.xml'];

  const hasRequired = requiredFiles.every(file => files[file]);
  const hasWorksheet = sheetPaths.some(path => path !== undefined && files[path] !== undefined);

  return hasRequired && hasWorksheet;
};
