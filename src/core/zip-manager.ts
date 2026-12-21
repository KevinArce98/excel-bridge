import { zipSync, strToU8, unzipSync, strFromU8 } from 'fflate';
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
  const zipConfig: Record<string, Uint8Array | [Uint8Array, { level: 0 }]> = {};

  for (const [path, content] of Object.entries(files)) {
    const cleanPath = path.startsWith('/') ? path.slice(1) : path;
    zipConfig[cleanPath] = typeof content === 'string' ? strToU8(content) : [content, { level: 0 }];
  }

  return new Uint8Array(zipSync(zipConfig, { level: 6 }));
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
): Record<string, Uint8Array> => {
  try {
    return unzipSync(buffer, {
      filter: ({ name, originalSize }) => {
        if (select && !select(name)) return false;
        if (budget) takeFromBudget(budget, name, originalSize);
        return true;
      },
    });
  } catch (cause) {
    throw cause instanceof ExcelBridgeError
      ? cause
      : new ExcelBridgeError('INVALID_FILE', 'Invalid Excel file: Unable to extract ZIP contents', {
          cause,
        });
  }
};

export const extractParts = (
  buffer: Uint8Array,
  select?: (path: string) => boolean,
  budget?: PartBudget
): ExcelFiles => {
  const files: ExcelFiles = {};
  for (const [path, content] of Object.entries(extractBinaryParts(buffer, select, budget))) {
    files[path] = strFromU8(content);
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
