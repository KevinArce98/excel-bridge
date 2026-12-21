import { invalidInput } from '../core/errors';
import { formatRange, indexToColumnLetter, parseRange } from '../core/cell-ref';
import type { CellRange } from '../core/cell-ref';
import { escapeXml, escapeXmlAttr } from '../core/xml-escape';
import { XML_NS } from '../core/constants';
import { splitCell } from '../core/cells';
import {
  BUILT_IN_TABLE_STYLE,
  DEFAULT_TABLE_STYLE,
  TABLE_STYLE_FLAGS,
  isTableStyle,
} from '../core/rule-names';
import { nextNumber } from '../core/drawings';
import type {
  AttachmentPackage,
  AttachmentSheet,
  PackageCounters,
  SheetTable,
} from '../core/drawings';
import type {
  CellValue,
  TableDefinition,
  TableOptions,
  TotalsRowFunction,
  TotalsRowValue,
} from '../core/types';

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

const OPEN_RANGE = /^([^:]+):\$?([A-Za-z]{1,3})$/;

interface TableSpan {
  range: CellRange;
  open: boolean;
}

const parseTableRange = (range: string): TableSpan => {
  const open = OPEN_RANGE.exec(String(range));
  if (!open) return { range: parseRange(range), open: false };
  const { start } = parseRange(open[1]);
  const lastCol = parseRange(`${open[2]}1`).start.col;
  const [first, last] = [start.col, lastCol].sort((a, b) => a - b);
  return {
    range: { start: { row: start.row, col: first }, end: { row: start.row, col: last } },
    open: true,
  };
};

export const isOpenTableRange = (range: string): boolean => parseTableRange(range).open;

const formatTableRange = ({ range, open }: TableSpan): string =>
  open
    ? `${formatRange({ start: range.start, end: range.start })}:${indexToColumnLetter(range.end.col)}`
    : formatRange(range);

const checkRowCount = (table: TableOptions, range: CellRange): void => {
  const minimum = table.totalsRow ? 3 : 2;
  if (range.end.row - range.start.row + 1 < minimum) {
    throw invalidInput(
      `Table "${table.name}" needs at least ${minimum} rows: a header${table.totalsRow ? ', a data row and the totals row' : ' and a data row'}`
    );
  }
};

const resolveSpan = (table: TableDefinition, span: TableSpan, lastRow: number): CellRange =>
  span.open
    ? {
        start: span.range.start,
        end: { row: lastRow + (table.totalsRow ? 1 : 0), col: span.range.end.col },
      }
    : span.range;

const overlaps = (a: CellRange, b: CellRange): boolean =>
  a.start.row <= b.end.row &&
  b.start.row <= a.end.row &&
  a.start.col <= b.end.col &&
  b.start.col <= a.end.col;

const isEmpty = (value: CellValue): boolean => value === null || value === undefined;

const structuredName = (column: string): string => column.replace(/['[\]#]/g, "'$&");

const NAME_CHARACTER = /[\p{L}\p{N}_.\\]/u;

const closingQuote = (text: string, open: number): number => {
  let index = open + 1;
  while (index < text.length) {
    if (text[index] !== text[open]) index++;
    else if (text[index + 1] === text[open]) index += 2;
    else return index + 1;
  }
  return text.length;
};

const closingBracket = (text: string, open: number): number => {
  let depth = 0;
  for (let index = open; index < text.length; index++) {
    if (text[index] === "'") index++;
    else if (text[index] === '[') depth++;
    else if (text[index] === ']' && --depth === 0) return index + 1;
  }
  return text.length + 1;
};

const thisRow = (inner: string): string => {
  if (!inner.startsWith('@')) return inner;
  const column = inner.slice(1);
  if (column === '') return '#This Row';
  return `[#This Row],${column.startsWith('[') ? column : `[${column}]`}`;
};

export const qualifyFormula = (formula: string, tableName: string): string => {
  let output = '';
  let index = 0;
  while (index < formula.length) {
    const character = formula[index];
    if (character === '"' || character === "'") {
      const end = closingQuote(formula, index);
      output += formula.slice(index, end);
      index = end;
      continue;
    }
    if (character !== '[') {
      output += character;
      index++;
      continue;
    }
    const end = closingBracket(formula, index);
    if (end > formula.length) return output + formula.slice(index);
    const inner = formula.slice(index + 1, end - 1);
    const external = /^\d+$/.test(inner) && NAME_CHARACTER.test(formula[end] ?? '');
    const qualified = index > 0 && NAME_CHARACTER.test(formula[index - 1]);
    output += external
      ? formula.slice(index, end)
      : `${qualified ? '' : tableName}[${thisRow(inner)}]`;
    index = end;
  }
  return output;
};

const formulaOf = (total: TotalsRowValue | undefined): string | undefined =>
  typeof total === 'object' && 'formula' in total ? total.formula : undefined;

const blockedRanges = (sheet: AttachmentSheet) => {
  const autoFilter = sheet.options?.autoFilter;
  return [
    ...(autoFilter ? [[parseRange(autoFilter.range), 'the sheet autoFilter'] as const] : []),
    ...(sheet.mergeCells ?? []).map(merge => [parseRange(merge), `merged cells ${merge}`] as const),
  ];
};

const checkPlacement = (
  table: TableDefinition,
  range: CellRange,
  placed: CellRange[],
  blocked: ReturnType<typeof blockedRanges>
): void => {
  if (placed.some(other => overlaps(other, range))) {
    throw invalidInput(`Table "${table.name}" overlaps another table`);
  }
  for (const [other, label] of blocked) {
    if (overlaps(other, range)) throw invalidInput(`Table "${table.name}" overlaps ${label}`);
  }
  placed.push(range);
};

const claimName = (table: TableDefinition, names: Set<string>): void => {
  const key = table.name.toLowerCase();
  if (names.has(key)) throw invalidInput(`Two tables are named "${table.name}"`);
  names.add(key);
};

const readHeaders = (
  table: TableDefinition,
  range: CellRange,
  row: CellValue[] | undefined
): string[] => {
  const headers: string[] = [];
  for (let col = range.start.col; col <= range.end.col; col++) {
    const { formula, value } = splitCell(row?.[col]);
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
  for (const column of Object.keys(table.totalsRow ?? {})) {
    if (!headers.includes(column)) {
      throw invalidInput(`Table "${table.name}" has no column "${column}"`);
    }
  }
  return headers;
};

const withTotals = (
  table: TableDefinition,
  range: CellRange,
  headers: string[],
  row: CellValue[] | undefined
): CellValue[] | undefined => {
  let filled: CellValue[] | undefined;
  for (const [column, total] of Object.entries(table.totalsRow ?? {})) {
    const col = range.start.col + headers.indexOf(column);
    if (!isEmpty(row?.[col])) continue;
    filled ??= [...(row ?? [])];
    const formula = formulaOf(total);
    filled[col] =
      typeof total === 'string'
        ? {
            formula: `SUBTOTAL(${SUBTOTAL_CODES[total]},${table.name}[${structuredName(column)}])`,
          }
        : formula !== undefined
          ? { formula: qualifyFormula(formula, table.name) }
          : (total as { label: string }).label;
  }
  return filled;
};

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
      const formula = formulaOf(total);
      const calculated = table.calculatedColumns?.[header];
      const totalAttribute =
        typeof total === 'string'
          ? ` totalsRowFunction="${total}"`
          : formula !== undefined
            ? ' totalsRowFunction="custom"'
            : total
              ? ` totalsRowLabel="${escapeXmlAttr((total as { label: string }).label)}"`
              : '';
      const children =
        (calculated === undefined
          ? ''
          : `<calculatedColumnFormula>${escapeXml(qualifyFormula(calculated, table.name))}</calculatedColumnFormula>`) +
        (formula === undefined
          ? ''
          : `<totalsRowFormula>${escapeXml(qualifyFormula(formula, table.name))}</totalsRowFormula>`);
      const open = `<tableColumn id="${index + 1}" name="${escapeXmlAttr(header)}"${totalAttribute}`;
      return children ? `${open}>${children}</tableColumn>` : `${open}/>`;
    })
    .join('');
  const flags = TABLE_STYLE_FLAGS.map(
    flag => ` ${flag}="${(table[flag] ?? flag === 'showRowStripes') ? 1 : 0}"`
  ).join('');
  const style = table.style ?? DEFAULT_TABLE_STYLE;
  const styleName = style === 'none' ? '' : ` name="${escapeXmlAttr(style)}"`;
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<table xmlns="${XML_NS.spreadsheetml}" id="${id}" name="${table.name}" displayName="${table.name}" ref="${formatRange(range)}"${totals ? ' totalsRowCount="1"' : ' totalsRowShown="0"'}><autoFilter ref="${formatRange(filterRange)}"/><tableColumns count="${headers.length}">${columns}</tableColumns><tableStyleInfo${styleName}${flags}/></table>`;
};

const fillCell = (
  data: CellValue[][],
  source: CellValue[][],
  row: number,
  col: number,
  value: CellValue
): CellValue[][] => {
  if (!isEmpty(data[row]?.[col])) return data;
  const next = data === source ? source.slice() : data;
  const cells = (next[row] = [...(next[row] ?? [])]);
  cells[col] = value;
  return next;
};

const tablePath = (id: number): string => `xl/tables/table${id}.xml`;

const tableAttachment = (paths: string[]) => ({
  overrides: paths.map(path => [path, TABLE_CONTENT_TYPE] as const),
  relationships: paths.map(path => [TABLE_RELATIONSHIP, `../${path.slice(3)}`] as const),
  sheetXml: (ids: string[]) =>
    `\n  <tableParts count="${ids.length}">${ids.map(id => `<tablePart r:id="${id}"/>`).join('')}</tableParts>`,
});

interface StreamedTable {
  table: TableDefinition;
  span: TableSpan;
  id: number;
  headers?: string[];
}

const streamTables = (
  items: readonly SheetTable[],
  counters: PackageCounters,
  sheet: AttachmentSheet
) => {
  const blocked = blockedRanges(sheet);
  const placed: CellRange[] = [];
  const tables: StreamedTable[] = items.map(({ table }) => {
    claimName(table, counters.names);
    const span = parseTableRange(table.range);
    checkPlacement(table, resolveSpan(table, span, span.range.start.row + 1), placed, blocked);
    return { table, span, id: nextNumber(counters, 'table') };
  });

  return {
    parts: [],
    ...tableAttachment(tables.map(({ id }) => tablePath(id))),
    row: (cells: CellValue[], rowIndex: number): CellValue[] => {
      let row = cells;
      for (const entry of tables) {
        const { table, span } = entry;
        if (rowIndex === span.range.start.row) entry.headers = readHeaders(table, span.range, row);
        if (!span.open && table.totalsRow && rowIndex === span.range.end.row) {
          row = withTotals(table, span.range, entry.headers as string[], row) ?? row;
        }
      }
      return row;
    },
    finishStream: (rowCount: number) => {
      const finalPlaced: CellRange[] = [];
      const rows: Array<readonly [number, CellValue[]]> = [];
      const parts = tables.map(({ table, span, id, headers }) => {
        const range = resolveSpan(table, span, rowCount - 1);
        if (span.open) checkRowCount(table, range);
        const columns = headers ?? readHeaders(table, range, undefined);
        checkPlacement(table, range, finalPlaced, blocked);
        if (table.totalsRow && range.end.row >= rowCount) {
          rows.push([range.end.row, withTotals(table, range, columns, undefined) as CellValue[]]);
        }
        return [tablePath(id), tableXml(id, table, range, columns)] as const;
      });
      return { parts, rows };
    },
  };
};

const tablePackage: AttachmentPackage<SheetTable> = {
  prepare: (items, counters, sheet) => {
    const source = sheet.data ?? [];
    let data = source;
    const placed: CellRange[] = [];
    const blocked = blockedRanges(sheet);

    const files = items.map(({ table }) => {
      const span = parseTableRange(table.range);
      const range = resolveSpan(table, span, source.length - 1);
      claimName(table, counters.names);
      if (span.open) checkRowCount(table, range);
      checkPlacement(table, range, placed, blocked);
      const headers = readHeaders(table, range, source[range.start.row]);
      const filled = withTotals(table, range, headers, data[range.end.row]);
      if (filled) {
        if (data === source) data = source.slice();
        data[range.end.row] = filled;
      }

      const style = table.style;
      if (
        style !== undefined &&
        style !== 'none' &&
        !isTableStyle(style) &&
        !counters.tableStyles?.has(style.toLowerCase())
      ) {
        throw invalidInput(
          `Table "${table.name}" uses table style "${style}", which is not built in: add tableStyle('${style}', ...) to the tableStyles option`
        );
      }

      const columnOf = (column: string): number => {
        const index = headers.indexOf(column);
        if (index === -1) throw invalidInput(`Table "${table.name}" has no column "${column}"`);
        return range.start.col + index;
      };
      const lastBodyRow = table.totalsRow ? range.end.row - 1 : range.end.row;
      for (const [column, formula] of Object.entries(table.calculatedColumns ?? {})) {
        const col = columnOf(column);
        const cell = { formula: qualifyFormula(formula, table.name) };
        for (let row = range.start.row + 1; row <= lastBodyRow; row++) {
          data = fillCell(data, source, row, col, cell);
        }
      }

      const id = nextNumber(counters, 'table');
      return [tablePath(id), tableXml(id, table, range, headers)] as const;
    });

    return {
      parts: files,
      ...tableAttachment(files.map(([path]) => path)),
      ...(data === source ? {} : { data }),
    };
  },
  stream: streamTables,
};

const checkTotals = (name: string, totals: unknown): void => {
  if (totals === undefined) return;
  if (typeof totals !== 'object' || totals === null) {
    throw invalidInput(
      `totalsRow of table "${name}" must map column names to a function, a label or a formula`
    );
  }
  for (const [column, total] of Object.entries(totals)) {
    const valid =
      typeof total === 'string'
        ? Object.hasOwn(SUBTOTAL_CODES, total)
        : typeof (total as { label?: unknown } | null)?.label === 'string' ||
          isFormula((total as { formula?: unknown } | null)?.formula);
    if (!valid) {
      throw invalidInput(
        `Totals for column "${column}" of table "${name}" must be ${Object.keys(SUBTOTAL_CODES).join(', ')}, { label } or { formula }`
      );
    }
  }
};

const isFormula = (formula: unknown): formula is string =>
  typeof formula === 'string' && formula.trim() !== '';

const checkCalculatedColumns = (name: string, columns: unknown): void => {
  if (columns === undefined) return;
  if (typeof columns !== 'object' || columns === null || !Object.values(columns).every(isFormula)) {
    throw invalidInput(`calculatedColumns of table "${name}" must map column names to formulas`);
  }
};

const checkStyle = (name: string, style: unknown): void => {
  if (style === undefined || style === 'none' || isTableStyle(style)) return;
  if (
    typeof style !== 'string' ||
    style.trim() === '' ||
    style.length > 255 ||
    BUILT_IN_TABLE_STYLE.test(style)
  ) {
    throw invalidInput(
      `Unknown table style "${String(style)}" for table "${name}": use TableStyleLight1-21, TableStyleMedium1-28, TableStyleDark1-11, 'none' or the name of a tableStyle()`
    );
  }
};

export const table = (range: string, options: TableOptions): SheetTable => {
  const span = parseTableRange(range);
  const settings = options ?? ({} as TableOptions);
  const { name, style, totalsRow, calculatedColumns } = settings;
  if (typeof name !== 'string' || !TABLE_NAME.test(name) || CELL_REFERENCE_LIKE.test(name)) {
    throw invalidInput(
      `Invalid table name "${String(name)}": start with a letter or _, use letters, digits, _ or ., no spaces, and do not look like a cell reference`
    );
  }
  checkStyle(name, style);
  for (const flag of TABLE_STYLE_FLAGS) {
    if (settings[flag] !== undefined && typeof settings[flag] !== 'boolean') {
      throw invalidInput(`${flag} of table "${name}" must be true or false`);
    }
  }
  checkTotals(name, totalsRow);
  checkCalculatedColumns(name, calculatedColumns);
  if (!span.open) checkRowCount(settings, span.range);

  const definition: TableDefinition = { range: formatTableRange(span), name };
  if (style !== undefined) definition.style = style;
  for (const flag of TABLE_STYLE_FLAGS) {
    if (settings[flag] !== undefined) definition[flag] = settings[flag];
  }
  if (totalsRow) {
    definition.totalsRow = Object.fromEntries(
      Object.entries(totalsRow).map(([column, total]) => [
        column,
        typeof total === 'string'
          ? total
          : 'formula' in total
            ? { formula: total.formula }
            : { label: total.label },
      ])
    );
  }
  if (calculatedColumns) definition.calculatedColumns = { ...calculatedColumns };
  return { table: definition, tablePackage };
};
