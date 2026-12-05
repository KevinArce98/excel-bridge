import { ExcelBridgeError, invalidInput } from '../core/errors';
import { validateColIndex, validateRowIndex } from '../core/date-utils';
import type { CellValue } from '../core/types';
import { TemplatePackage } from './package';
import type { SheetPart, TemplateOptions } from './package';
import { scanSheet, writeCells } from './sheet-xml';
import type { CellWrite, SheetNode } from './sheet-xml';
import { cellPosition, cellReference, cellRenderer, cellText, formulaGuard } from './cell-xml';

export type { TemplateOptions } from './package';

export type TemplateValue = CellValue | CellValue[][];

export type TemplateData = Record<string, TemplateValue>;

export interface CellEdit {
  sheet: string;
  cell: string;
  value: CellValue;
}

type Writes = Map<number, CellWrite<CellValue>>;

const PLACEHOLDER = /\{\{\s*([^{}]+?)\s*\}\}/g;
const WHOLE_PLACEHOLDER = /^\{\{\s*([^{}]+?)\s*\}\}$/;
const MAX_COLUMNS = 16384;

const positionKey = (row: number, col: number): number => row * MAX_COLUMNS + col;

const rewriteSheet = (
  pkg: TemplatePackage,
  part: SheetPart,
  xml: string,
  sheet: SheetNode,
  writes: Writes
): void => {
  if (!writes.size) return;
  const guard = formulaGuard(sheet, part.name);
  for (const { row, col } of writes.values()) guard(row, col);
  pkg.replace(
    part.path,
    writeCells(xml, sheet, [...writes.values()], cellRenderer(pkg, sheet, part.name))
  );
};

const inlineText = (value: TemplateValue, key: string, where: string): string => {
  if (value === null || value === undefined) return '';
  if (typeof value === 'string' || typeof value === 'number') return String(value);
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  if (typeof value === 'object' && 'text' in value && typeof value.text === 'string') {
    return value.text;
  }
  throw invalidInput(
    `{{${key}}} sits inside longer text in ${where}, so its value must be text, a number or a boolean`
  );
};

const blockRows = (value: CellValue[][], key: string): CellValue[][] => {
  value.forEach((row, index) => {
    if (!Array.isArray(row)) {
      throw invalidInput(`{{${key}}} needs a 2D array, but row ${index} is not an array`);
    }
  });
  return value;
};

export const fillTemplate = (
  input: Uint8Array | ArrayBuffer,
  data: TemplateData,
  options?: TemplateOptions
): Uint8Array => {
  if (!data || typeof data !== 'object' || Array.isArray(data)) {
    throw invalidInput('fillTemplate needs an object that maps placeholder names to values');
  }
  const pkg = new TemplatePackage(input, options);
  const sharedStrings = pkg.sharedStrings();
  const sharedPlaceholders = sharedStrings.some(text => text.includes('{{'));
  const has = (key: string) => Object.prototype.hasOwnProperty.call(data, key);

  for (const part of pkg.sheets) {
    const xml = pkg.text(part.path);
    if (xml === undefined || !(sharedPlaceholders || xml.includes('{{'))) continue;
    const sheet = scanSheet(xml, part.path);
    if (!sheet) continue;
    const writes: Writes = new Map();
    const write = (row: number, col: number, value: CellValue, style?: string) => {
      validateRowIndex(row);
      validateColIndex(col);
      const key = positionKey(row, col);
      if (writes.has(key)) {
        throw invalidInput(`Two placeholders fill ${cellReference(part.name, row, col)}`);
      }
      writes.set(key, { row, col, value, style });
    };

    for (const row of sheet.rows) {
      for (const cell of row.cells) {
        const text = cellText(cell, sheet.prefix, sharedStrings);
        if (text === undefined || !text.includes('{{')) continue;
        const where = cellReference(part.name, row.index, cell.col);
        const whole = WHOLE_PLACEHOLDER.exec(text)?.[1];

        if (whole !== undefined && has(whole)) {
          const value = data[whole];
          if (!Array.isArray(value)) {
            write(row.index, cell.col, value, cell.style);
            continue;
          }
          const rows = blockRows(value, whole);
          const columnStyles = new Map(row.cells.map(sibling => [sibling.col, sibling.style]));
          rows.forEach((values, rowOffset) =>
            values.forEach((blockValue, colOffset) => {
              const col = cell.col + colOffset;
              const style = columnStyles.has(col) ? columnStyles.get(col) : cell.style;
              write(row.index + rowOffset, col, blockValue, style);
            })
          );
          if (!writes.has(positionKey(row.index, cell.col))) {
            write(row.index, cell.col, null, cell.style);
          }
          continue;
        }

        const replaced = text.replace(PLACEHOLDER, (placeholder, key: string) =>
          has(key) ? inlineText(data[key], key, where) : placeholder
        );
        if (replaced !== text) write(row.index, cell.col, replaced, cell.style);
      }
    }
    rewriteSheet(pkg, part, xml, sheet, writes);
  }
  return pkg.save();
};

export const patchWorkbook = (
  input: Uint8Array | ArrayBuffer,
  edits: CellEdit[],
  options?: TemplateOptions
): Uint8Array => {
  if (!Array.isArray(edits)) throw invalidInput('patchWorkbook needs an array of cell edits');
  const pkg = new TemplatePackage(input, options);
  const writesBySheet = new Map<SheetPart, Writes>();

  for (const edit of edits) {
    const part = pkg.sheets.find(candidate => candidate.name === edit?.sheet);
    if (!part) throw invalidInput(`No sheet named "${String(edit?.sheet)}"`);
    const { row, col } = cellPosition(edit.cell);
    const writes = writesBySheet.get(part) ?? new Map();
    writes.set(positionKey(row, col), { row, col, value: edit.value });
    writesBySheet.set(part, writes);
  }

  for (const [part, writes] of writesBySheet) {
    const xml = pkg.text(part.path);
    if (xml === undefined) {
      throw new ExcelBridgeError('INVALID_FILE', `Sheet "${part.name}" has no part ${part.path}`);
    }
    const sheet = scanSheet(xml, part.path);
    if (!sheet) throw invalidInput(`Sheet "${part.name}" is not a worksheet`);
    rewriteSheet(pkg, part, xml, sheet, writes);
  }
  return pkg.save();
};
