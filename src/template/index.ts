import { ExcelBridgeError, invalidInput } from '../core/errors';
import { EXCEL_LIMITS, validateColIndex, validateRowIndex } from '../core/date-utils';
import type { CellValue } from '../core/types';
import { TemplatePackage } from './package';
import type { SheetPart, TemplateOptions } from './package';
import { scanSheet, writeCells } from './sheet-xml';
import type { CellWrite, SheetNode } from './sheet-xml';
import { cellPosition, cellReference, cellRenderer, cellText, formulaGuard } from './cell-xml';
import { duplicateSheetRow } from './rows';

export type { TemplateOptions } from './package';

export type TemplateValue = CellValue | CellValue[][];

export type TemplateData = Record<string, TemplateValue>;

export interface FillTemplateOptions extends TemplateOptions {
  insertRows?: boolean;
}

export interface CellEdit {
  sheet: string;
  cell: string;
  value: CellValue;
}

export interface DuplicateRowEdit {
  sheet: string;
  duplicateRow: number;
  count?: number;
}

type Writes = Map<number, CellWrite<CellValue>>;

interface Placement extends CellWrite<CellValue> {
  copy: number;
  fromBlock: boolean;
}

interface SheetPlan {
  part: SheetPart;
  placements: Map<string, Placement>;
  growth: Map<number, number>;
}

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

const placementKey = (row: number, copy: number, col: number): string => `${row}:${copy}:${col}`;

const rowMapping = (growth: Map<number, number>) => {
  const grown = [...growth];
  return (row: number): number =>
    grown.reduce((total, [anchor, count]) => (anchor < row ? total + count : total), row);
};

const planSheet = (
  part: SheetPart,
  sheet: SheetNode,
  data: TemplateData,
  sharedStrings: string[],
  insertRows: boolean
): SheetPlan => {
  const placements = new Map<string, Placement>();
  const growth = new Map<number, number>();
  const blocks: Array<{ row: number; col: number; style?: string }> = [];
  const has = (key: string) => Object.prototype.hasOwnProperty.call(data, key);
  const place = (
    row: number,
    copy: number,
    col: number,
    value: CellValue,
    style: string | undefined,
    fromBlock = false
  ) => {
    const key = placementKey(row, copy, col);
    if (placements.has(key)) {
      const finalRow = rowMapping(growth)(row) + copy;
      throw invalidInput(`Two placeholders fill ${cellReference(part.name, finalRow, col)}`);
    }
    placements.set(key, { row, copy, col, value, style, fromBlock });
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
          place(row.index, 0, cell.col, value, cell.style);
          continue;
        }
        const rows = blockRows(value, whole);
        const grows = insertRows && rows.length > 1;
        const columnStyles = new Map(row.cells.map(sibling => [sibling.col, sibling.style]));
        rows.forEach((values, rowOffset) =>
          values.forEach((blockValue, colOffset) => {
            const col = cell.col + colOffset;
            const style = columnStyles.has(col) ? columnStyles.get(col) : cell.style;
            if (grows) place(row.index, rowOffset, col, blockValue, style, true);
            else place(row.index + rowOffset, 0, col, blockValue, style, true);
          })
        );
        if (!placements.has(placementKey(row.index, 0, cell.col))) {
          place(row.index, 0, cell.col, null, cell.style, true);
        }
        if (grows) {
          growth.set(row.index, Math.max(growth.get(row.index) ?? 0, rows.length - 1));
          blocks.push({ row: row.index, col: cell.col, style: cell.style });
        }
        continue;
      }

      const replaced = text.replace(PLACEHOLDER, (placeholder, key: string) =>
        has(key) ? inlineText(data[key], key, where) : placeholder
      );
      if (replaced !== text) place(row.index, 0, cell.col, replaced, cell.style);
    }
  }

  for (const [row, count] of growth) {
    const repeated = [...placements.values()].filter(
      placement => placement.row === row && placement.copy === 0 && !placement.fromBlock
    );
    for (let copy = 1; copy <= count; copy++) {
      for (const block of blocks) {
        if (block.row === row && !placements.has(placementKey(row, copy, block.col))) {
          place(row, copy, block.col, null, block.style, true);
        }
      }
      for (const placement of repeated) {
        if (!placements.has(placementKey(row, copy, placement.col))) {
          place(row, copy, placement.col, placement.value, placement.style);
        }
      }
    }
  }
  return { part, placements, growth };
};

export const fillTemplate = (
  input: Uint8Array | ArrayBuffer,
  data: TemplateData,
  options?: FillTemplateOptions
): Uint8Array => {
  if (!data || typeof data !== 'object' || Array.isArray(data)) {
    throw invalidInput('fillTemplate needs an object that maps placeholder names to values');
  }
  const pkg = new TemplatePackage(input, options);
  const sharedStrings = pkg.sharedStrings();
  const sharedPlaceholders = sharedStrings.some(text => text.includes('{{'));
  const insertRows = options?.insertRows === true;
  const plans: SheetPlan[] = [];

  for (const part of pkg.sheets) {
    const xml = pkg.text(part.path);
    if (xml === undefined || !(sharedPlaceholders || xml.includes('{{'))) continue;
    const sheet = scanSheet(xml, part.path);
    if (!sheet) continue;
    const plan = planSheet(part, sheet, data, sharedStrings, insertRows);
    if (plan.placements.size) plans.push(plan);
  }

  for (const { part, growth } of plans) {
    [...growth]
      .sort(([a], [b]) => b - a)
      .forEach(([row, count]) => duplicateSheetRow(pkg, part, row, count));
  }

  for (const { part, placements, growth } of plans) {
    const xml = pkg.text(part.path) as string;
    const sheet = scanSheet(xml, part.path) as SheetNode;
    const finalRow = rowMapping(growth);
    const writes: Writes = new Map();
    for (const { row, copy, col, value, style } of placements.values()) {
      const target = finalRow(row) + copy;
      validateRowIndex(target);
      validateColIndex(col);
      writes.set(positionKey(target, col), { row: target, col, value, style });
    }
    rewriteSheet(pkg, part, xml, sheet, writes);
  }
  return pkg.save();
};

const isRowEdit = (edit: CellEdit | DuplicateRowEdit): edit is DuplicateRowEdit =>
  typeof edit === 'object' && edit !== null && 'duplicateRow' in edit;

const checkRowEdit = ({ duplicateRow: row, count = 1 }: DuplicateRowEdit): number => {
  const lastRow = EXCEL_LIMITS.MAX_ROWS;
  if (!Number.isInteger(row) || row < 1 || row >= lastRow) {
    throw invalidInput(`duplicateRow ${row} must be a row number from 1 to ${lastRow - 1}`);
  }
  if (!Number.isInteger(count) || count < 1 || row + count > lastRow) {
    throw invalidInput(`count ${count} must be a whole number from 1 to ${lastRow - row}`);
  }
  return count;
};

export const patchWorkbook = (
  input: Uint8Array | ArrayBuffer,
  edits: Array<CellEdit | DuplicateRowEdit>,
  options?: TemplateOptions
): Uint8Array => {
  if (!Array.isArray(edits)) throw invalidInput('patchWorkbook needs an array of cell edits');
  const pkg = new TemplatePackage(input, options);
  let writesBySheet = new Map<SheetPart, Writes>();
  const flush = () => {
    for (const [part, writes] of writesBySheet) {
      const xml = pkg.text(part.path);
      if (xml === undefined) {
        throw new ExcelBridgeError('INVALID_FILE', `Sheet "${part.name}" has no part ${part.path}`);
      }
      const sheet = scanSheet(xml, part.path);
      if (!sheet) throw invalidInput(`Sheet "${part.name}" is not a worksheet`);
      rewriteSheet(pkg, part, xml, sheet, writes);
    }
    writesBySheet = new Map();
  };

  for (const edit of edits) {
    const part = pkg.sheets.find(candidate => candidate.name === edit?.sheet);
    if (!part) throw invalidInput(`No sheet named "${String(edit?.sheet)}"`);
    if (isRowEdit(edit)) {
      const count = checkRowEdit(edit);
      flush();
      duplicateSheetRow(pkg, part, edit.duplicateRow - 1, count);
      continue;
    }
    const { row, col } = cellPosition(edit.cell);
    const writes = writesBySheet.get(part) ?? new Map();
    writes.set(positionKey(row, col), { row, col, value: edit.value });
    writesBySheet.set(part, writes);
  }
  flush();
  return pkg.save();
};
