import { ExcelBridgeError, invalidInput } from '../core/errors';
import { escapeXml } from '../core/xml-escape';
import { isExcelErrorValue, splitCell } from '../core/cells';
import { EXCEL_LIMITS, dateToExcelSerial, isDate, validateCellValue } from '../core/date-utils';
import { indexToCoordinate } from '../core/cell-ref';
import { parseXml } from '../reader/xml';
import type { CellValue } from '../core/types';
import { decodedText, stringItemText } from './package';
import type { TemplatePackage } from './package';
import type { CellNode, RenderedCell, SheetNode } from './sheet-xml';
import { attributeOf, parseCellReference } from './sheet-xml';
import type { CellRange } from '../core/cell-ref';
import { parseRange } from '../core/cell-ref';

const DAYS_BETWEEN_DATE_SYSTEMS = 1462;
const FORMULA_TAG = /<(?:[\w.-]+:)?f(?=[\s/>])[^>]*>/;
const SHARED_STRING_INDEX = /<(?:[\w.-]+:)?v(?:\s[^>]*)?>\s*(\d+)\s*</;

const escapeCellText = (text: string): string =>
  escapeXml(text)
    .replace(/_(?=x[0-9A-Fa-f]{4}_)/g, '_x005F_')
    .replace(/\r/g, '_x000D_');

export const cellReference = (sheetName: string, row: number, col: number): string =>
  `${sheetName}!${indexToCoordinate(row, col)}`;

export const cellRenderer =
  (pkg: TemplatePackage, sheet: SheetNode, sheetName: string) =>
  ({ row, col, value, style, existing }: RenderedCell<CellValue>): string => {
    const p = sheet.prefix;
    const ref = indexToCoordinate(row, col);
    const where = `${sheetName}!${ref}`;
    const styleId = style ?? existing?.style;
    const open = `<${p}c r="${ref}"${styleId === undefined ? '' : ` s="${styleId}"`}`;
    const close = `</${p}c>`;
    const { formula, value: result } = splitCell(value);
    const formulaXml = formula === undefined ? '' : `<${p}f>${escapeXml(formula)}</${p}f>`;
    const valueXml = (text: string | number) => `<${p}v>${text}</${p}v>`;

    if (result === null || result === undefined) {
      return formulaXml ? `${open}>${formulaXml}${close}` : `${open}/>`;
    }
    if (result instanceof Date) {
      if (!isDate(result)) throw invalidInput(`Cell ${where} holds an invalid Date`);
      if (!pkg.isDateStyle(styleId)) {
        throw invalidInput(
          `Cell ${where} needs a date number format to hold a Date. Format the cell as a date in the template`
        );
      }
      const serial = dateToExcelSerial(result) - (pkg.date1904 ? DAYS_BETWEEN_DATE_SYSTEMS : 0);
      return `${open}>${formulaXml}${valueXml(serial)}${close}`;
    }
    if (typeof result === 'number') {
      if (!Number.isFinite(result)) {
        throw invalidInput(`Cell ${where} holds ${result}, which a worksheet cannot store`);
      }
      return `${open}>${formulaXml}${valueXml(result)}${close}`;
    }
    if (typeof result === 'boolean') {
      return `${open} t="b">${formulaXml}${valueXml(result ? 1 : 0)}${close}`;
    }
    if (typeof result === 'object') {
      if ('error' in result && isExcelErrorValue(result.error)) {
        return `${open} t="e">${formulaXml}${valueXml(result.error)}${close}`;
      }
      throw invalidInput(`Cell ${where} holds a value a worksheet cannot store`);
    }
    const text = String(result);
    validateCellValue(text);
    if (formulaXml) {
      return `${open} t="str">${formulaXml}${valueXml(escapeCellText(text))}${close}`;
    }
    const space = text !== text.trim() ? ' xml:space="preserve"' : '';
    return `${open} t="inlineStr"><${p}is><${p}t${space}>${escapeCellText(text)}</${p}t></${p}is>${close}`;
  };

export const cellText = (
  cell: CellNode,
  prefix: string,
  sharedStrings: string[]
): string | undefined => {
  if (cell.type === 's') {
    const index = SHARED_STRING_INDEX.exec(cell.inner)?.[1];
    return index === undefined ? undefined : sharedStrings[Number(index)];
  }
  const isInline = cell.type === 'inlineStr';
  if (!isInline && !(cell.type === 'str' && !FORMULA_TAG.test(cell.inner))) return undefined;
  const tree = parseXml(`<${prefix}c>${cell.inner}</${prefix}c>`).c;
  return isInline ? stringItemText(tree?.is) : decodedText(tree?.v);
};

const contains = ({ start, end }: CellRange, row: number, col: number): boolean =>
  row >= start.row && row <= end.row && col >= start.col && col <= end.col;

export const formulaGuard = (sheet: SheetNode, sheetName: string) => {
  const masters = new Set<string>();
  const arrays: CellRange[] = [];
  for (const row of sheet.rows) {
    for (const cell of row.cells) {
      const tag = FORMULA_TAG.exec(cell.inner)?.[0];
      const ref = tag && attributeOf(tag, 'ref');
      if (!tag || !ref) continue;
      const type = attributeOf(tag, 't');
      if (type === 'shared') masters.add(`${row.index}:${cell.col}`);
      else if (type === 'array' || type === 'dataTable') {
        try {
          arrays.push(parseRange(ref));
        } catch {
          masters.add(`${row.index}:${cell.col}`);
        }
      }
    }
  }
  return (row: number, col: number): void => {
    if (masters.has(`${row}:${col}`)) {
      throw new ExcelBridgeError(
        'UNSUPPORTED',
        `Cell ${cellReference(sheetName, row, col)} holds the formula that other cells share. Editing it would break them`
      );
    }
    if (arrays.some(range => contains(range, row, col))) {
      throw new ExcelBridgeError(
        'UNSUPPORTED',
        `Cell ${cellReference(sheetName, row, col)} is inside an array formula or data table. Editing it would break it`
      );
    }
  };
};

export const cellPosition = (reference: string): { row: number; col: number } => {
  const position = typeof reference === 'string' ? parseCellReference(reference) : undefined;
  if (
    !position ||
    position.row < 0 ||
    position.row >= EXCEL_LIMITS.MAX_ROWS ||
    position.col >= EXCEL_LIMITS.MAX_COLS
  ) {
    throw invalidInput(`Invalid cell reference: ${String(reference)}`);
  }
  return position;
};
