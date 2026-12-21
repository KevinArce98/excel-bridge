import { invalidInput } from '../core/errors';
import { formatRange, parseRange } from '../core/cell-ref';
import type { CellRange } from '../core/cell-ref';
import { escapeXmlAttr } from '../core/xml-escape';
import { XML_NS } from '../core/constants';
import { splitCell } from '../core/cells';
import { DEFAULT_TABLE_STYLE, TABLE_STYLE_FLAGS, isTableStyle } from '../core/rule-names';
import { nextNumber } from '../core/drawings';
import type { AttachmentPackage, SheetTable } from '../core/drawings';
import type { CellValue, TableDefinition, TableOptions, TotalsRowFunction } from '../core/types';

export type { SheetTable } from '../core/drawings';

const SUBTOTAL_CODES: Record<TotalsRowFunction, number> = {
  average: 101,
  countNums: 102,
  count: 103,
  max: 104,
  min: 105,
  stdDev: 107,
  sum: 109,
  var: 110,
};

const TABLE_NAME = /^[A-Za-z_\\][A-Za-z0-9_.\\]{0,254}$/;
const CELL_REFERENCE_LIKE = /^(?:[A-Za-z]{1,3}\d+|[Rr]\d*[Cc]\d*|[RrCc])$/;

const TABLE_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml';
const TABLE_RELATIONSHIP =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/table';

const overlaps = (a: CellRange, b: CellRange): boolean =>
  a.start.row <= b.end.row &&
  b.start.row <= a.end.row &&
  a.start.col <= b.end.col &&
  b.start.col <= a.end.col;

const isEmpty = (value: CellValue): boolean => value === null || value === undefined;

const structuredName = (column: string): string => column.replace(/['[\]#]/g, "'$&");

const tableXml = (
  id: number,
  table: TableDefinition,
  range: CellRange,
  headers: string[]
): string => {
  const totals = table.totalsRow;
  const filterRange = totals ? { ...range, end: { ...range.end, row: range.end.row - 1 } } : range;
  const columns = headers
    .map((header, index) => {
      const total = totals?.[header];
      const totalAttribute =
        typeof total === 'string'
          ? ` totalsRowFunction="${total}"`
          : total
            ? ` totalsRowLabel="${escapeXmlAttr(total.label)}"`
            : '';
      return `<tableColumn id="${index + 1}" name="${escapeXmlAttr(header)}"${totalAttribute}/>`;
    })
    .join('');
  const flags = TABLE_STYLE_FLAGS.map(
    flag => ` ${flag}="${(table[flag] ?? flag === 'showRowStripes') ? 1 : 0}"`
  ).join('');
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<table xmlns="${XML_NS.spreadsheetml}" id="${id}" name="${table.name}" displayName="${table.name}" ref="${formatRange(range)}"${totals ? ' totalsRowCount="1"' : ' totalsRowShown="0"'}><autoFilter ref="${formatRange(filterRange)}"/><tableColumns count="${headers.length}">${columns}</tableColumns><tableStyleInfo name="${table.style ?? DEFAULT_TABLE_STYLE}"${flags}/></table>`;
};

const tablePackage: AttachmentPackage<SheetTable> = {
  prepare: (items, counters, sheet) => {
    const source = sheet.data ?? [];
    let data = source;
    const placed: CellRange[] = [];
    const autoFilter = sheet.options?.autoFilter;
    const blocked = [
      ...(autoFilter ? [[parseRange(autoFilter.range), 'the sheet autoFilter'] as const] : []),
      ...(sheet.mergeCells ?? []).map(
        merge => [parseRange(merge), `merged cells ${merge}`] as const
      ),
    ];

    const files = items.map(({ table }) => {
      const range = parseRange(table.range);
      const key = table.name.toLowerCase();
      if (counters.names.has(key)) throw invalidInput(`Two tables are named "${table.name}"`);
      counters.names.add(key);
      if (placed.some(other => overlaps(other, range))) {
        throw invalidInput(`Table "${table.name}" overlaps another table`);
      }
      for (const [other, label] of blocked) {
        if (overlaps(other, range)) throw invalidInput(`Table "${table.name}" overlaps ${label}`);
      }
      placed.push(range);

      const headers: string[] = [];
      for (let col = range.start.col; col <= range.end.col; col++) {
        const { formula, value } = splitCell(source[range.start.row]?.[col]);
        const header = formula === undefined && typeof value === 'string' ? value : '';
        if (!header.trim()) {
          throw invalidInput(
            `Table "${table.name}" needs a text header in ${formatRange({ start: { row: range.start.row, col }, end: { row: range.start.row, col } })}`
          );
        }
        if (headers.some(other => other.toLowerCase() === header.toLowerCase())) {
          throw invalidInput(`Table "${table.name}" has two columns named "${header}"`);
        }
        headers.push(header);
      }

      const totals = table.totalsRow;
      if (totals) {
        const totalsRow = range.end.row;
        for (const column of Object.keys(totals)) {
          const index = headers.indexOf(column);
          if (index === -1) throw invalidInput(`Table "${table.name}" has no column "${column}"`);
          const col = range.start.col + index;
          if (!isEmpty(data[totalsRow]?.[col])) continue;
          const total = totals[column];
          if (data === source) data = source.slice();
          const row = (data[totalsRow] = [...(data[totalsRow] ?? [])]);
          row[col] =
            typeof total === 'string'
              ? {
                  formula: `SUBTOTAL(${SUBTOTAL_CODES[total]},${table.name}[${structuredName(column)}])`,
                }
              : total.label;
        }
      }

      const id = nextNumber(counters, 'table');
      return [`xl/tables/table${id}.xml`, tableXml(id, table, range, headers)] as const;
    });

    return {
      parts: files,
      overrides: files.map(([path]) => [path, TABLE_CONTENT_TYPE] as const),
      relationships: files.map(([path]) => [TABLE_RELATIONSHIP, `../${path.slice(3)}`] as const),
      sheetXml: ids =>
        `\n  <tableParts count="${ids.length}">${ids.map(id => `<tablePart r:id="${id}"/>`).join('')}</tableParts>`,
      ...(data === source ? {} : { data }),
    };
  },
};

const checkTotals = (name: string, totals: unknown): void => {
  if (totals === undefined) return;
  if (typeof totals !== 'object' || totals === null) {
    throw invalidInput(
      `totalsRow of table "${name}" must map column names to a function or a label`
    );
  }
  for (const [column, total] of Object.entries(totals)) {
    const valid =
      typeof total === 'string'
        ? Object.hasOwn(SUBTOTAL_CODES, total)
        : typeof (total as { label?: unknown } | null)?.label === 'string';
    if (!valid) {
      throw invalidInput(
        `Totals for column "${column}" of table "${name}" must be ${Object.keys(SUBTOTAL_CODES).join(', ')} or { label }`
      );
    }
  }
};

export const table = (range: string, options: TableOptions): SheetTable => {
  const parsed = parseRange(range);
  const settings = options ?? ({} as TableOptions);
  const { name, style, totalsRow } = settings;
  if (typeof name !== 'string' || !TABLE_NAME.test(name) || CELL_REFERENCE_LIKE.test(name)) {
    throw invalidInput(
      `Invalid table name "${String(name)}": start with a letter or _, use letters, digits, _ or ., no spaces, and do not look like a cell reference`
    );
  }
  if (style !== undefined && !isTableStyle(style)) {
    throw invalidInput(
      `Unknown table style "${String(style)}": use TableStyleLight1-21, TableStyleMedium1-28 or TableStyleDark1-11`
    );
  }
  for (const flag of TABLE_STYLE_FLAGS) {
    if (settings[flag] !== undefined && typeof settings[flag] !== 'boolean') {
      throw invalidInput(`${flag} of table "${name}" must be true or false`);
    }
  }
  checkTotals(name, totalsRow);
  const minimumRows = totalsRow ? 3 : 2;
  if (parsed.end.row - parsed.start.row + 1 < minimumRows) {
    throw invalidInput(
      `Table "${name}" needs at least ${minimumRows} rows: a header${totalsRow ? ', a data row and the totals row' : ' and a data row'}`
    );
  }

  const definition: TableDefinition = { range: formatRange(parsed), name };
  if (style !== undefined) definition.style = style;
  for (const flag of TABLE_STYLE_FLAGS) {
    if (settings[flag] !== undefined) definition[flag] = settings[flag];
  }
  if (totalsRow) {
    definition.totalsRow = Object.fromEntries(
      Object.entries(totalsRow).map(([column, total]) => [
        column,
        typeof total === 'string' ? total : { label: total.label },
      ])
    );
  }
  return { table: definition, tablePackage };
};
