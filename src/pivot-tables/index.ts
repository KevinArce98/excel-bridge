import { invalidInput } from '../core/errors';
import { formatRange, parseRange, quoteSheetName } from '../core/cell-ref';
import type { CellCoord, CellRange } from '../core/cell-ref';
import { escapeXmlAttr } from '../core/xml-escape';
import { XML_NS } from '../core/constants';
import { EXCEL_LIMITS, dateToExcelSerial } from '../core/date-utils';
import { isRichText, splitCell } from '../core/cells';
import {
  DEFAULT_PIVOT_STYLE,
  PIVOT_SUMMARIZE_LABELS,
  isPivotStyle,
  splitSheetReference,
} from '../core/rule-names';
import { addWorkbookRelationship, nextNumber } from '../core/drawings';
import type {
  AttachmentPackage,
  AttachmentWorkbook,
  PackageFiles,
  SheetPivotTable,
} from '../core/drawings';
import type {
  CellStyle,
  CellValue,
  ExcelErrorValue,
  PivotSummarize,
  PivotTableDefinition,
  PivotTableOptions,
} from '../core/types';

export type { SheetPivotTable } from '../core/drawings';

type PivotValue = string | number | boolean | Date | { error: ExcelErrorValue } | null;

interface FieldStats {
  string?: boolean;
  number?: boolean;
  fraction?: boolean;
  date?: boolean;
  boolean?: boolean;
  error?: boolean;
  blank?: boolean;
  longText?: boolean;
  min: number;
  max: number;
  minDate?: Date;
  maxDate?: Date;
}

interface CacheField {
  name: string;
  stats: FieldStats;
  items: PivotValue[];
  listed: boolean;
}

interface AxisEntry {
  kind?: 'default' | 'grand';
  path: number[];
  key: string;
  data: number;
}

interface LaidOutValue {
  field: number;
  summarize: PivotSummarize;
  name: string;
  numberFormat?: string;
}

export interface PivotLayout {
  definition: PivotTableDefinition;
  sourceSheet: string;
  sourceRef: string;
  fields: CacheField[];
  records: PivotValue[][];
  itemIndexes: number[][];
  rows: number[];
  columns: number[];
  filters: number[];
  values: LaidOutValue[];
  order: number[][];
  rowEntries: AxisEntry[];
  colEntries: AxisEntry[];
  location: string;
  firstHeaderRow: number;
  firstDataRow: number;
}

interface Accumulator {
  count: number;
  numbers: number;
  sum: number;
  product: number;
  min: number;
  max: number;
  mean: number;
  squares: number;
  error?: ExcelErrorValue;
}

const RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
const CONTENT_TYPES = 'application/vnd.openxmlformats-officedocument.spreadsheetml.';
const PIVOT_VERSIONS = 'createdVersion="6" refreshedVersion="6" minRefreshableVersion="3"';
const DIVIDE_BY_ZERO = { error: '#DIV/0!' } as const;
const LONG_TEXT = 255;
const MAX_NAME_LENGTH = 255;
const DATE_NUM_FMT_ID = 14;
const BLANK_LABEL = '(blank)';

const attribute = (text: string): string =>
  escapeXmlAttr(text).replace(/\n/g, '&#10;').replace(/\r/g, '&#13;').replace(/\t/g, '&#9;');

const pad = (value: number, length = 2): string => String(value).padStart(length, '0');

const localIso = (date: Date): string =>
  `${pad(date.getFullYear(), 4)}-${pad(date.getMonth() + 1)}-${pad(date.getDate())}T${pad(date.getHours())}:${pad(date.getMinutes())}:${pad(date.getSeconds())}`;

const pivotValueOf = (cell: CellValue): PivotValue => {
  const { value } = splitCell(cell);
  if (value === null || value === undefined || value === '') return null;
  if (isRichText(value)) return value.richText.map(run => run.text).join('');
  if (value instanceof Date) return value;
  if (typeof value === 'object') return { error: value.error };
  return value;
};

const itemKey = (value: PivotValue): string => {
  if (value === null) return 'm';
  if (value instanceof Date) return `d${value.getTime()}`;
  if (typeof value === 'object') return `e${value.error}`;
  if (typeof value === 'string') return `s${value.toLowerCase()}`;
  return `${(typeof value)[0]}${value}`;
};

const rank = (value: PivotValue): number => {
  if (value === null) return 4;
  if (typeof value === 'number' || value instanceof Date) return 0;
  if (typeof value === 'string') return 1;
  return typeof value === 'boolean' ? 2 : 3;
};

const numberOf = (value: PivotValue): number | undefined =>
  typeof value === 'number' ? value : value instanceof Date ? dateToExcelSerial(value) : undefined;

const compareValues = (a: PivotValue, b: PivotValue): number => {
  const byRank = rank(a) - rank(b);
  if (byRank !== 0 || a === null) return byRank;
  const first = numberOf(a);
  if (first !== undefined) return first - (numberOf(b) as number);
  if (typeof a === 'string') return a.localeCompare(b as string, 'en', { sensitivity: 'base' });
  if (typeof a === 'boolean') return Number(a) - Number(b);
  return String((a as { error: string }).error).localeCompare((b as { error: string }).error);
};

const itemXml = (value: PivotValue): string => {
  if (value === null) return '<m/>';
  if (value instanceof Date) return `<d v="${localIso(value)}"/>`;
  if (typeof value === 'object') return `<e v="${value.error}"/>`;
  if (typeof value === 'string') return `<s v="${attribute(value)}"/>`;
  if (typeof value === 'boolean') return `<b v="${value ? 1 : 0}"/>`;
  return `<n v="${value}"/>`;
};

const label = (value: PivotValue): CellValue => {
  if (value === null) return BLANK_LABEL;
  return value instanceof Date || typeof value !== 'object' ? value : { error: value.error };
};

const labelText = (value: PivotValue): string => {
  if (value === null) return BLANK_LABEL;
  if (value instanceof Date) return localIso(value).slice(0, 10);
  if (typeof value === 'object') return value.error;
  return typeof value === 'boolean' ? String(value).toUpperCase() : String(value);
};

const trackValue = (stats: FieldStats, value: PivotValue): void => {
  if (value === null) stats.blank = true;
  else if (value instanceof Date) {
    stats.date = true;
    if (!stats.minDate || value < stats.minDate) stats.minDate = value;
    if (!stats.maxDate || value > stats.maxDate) stats.maxDate = value;
  } else if (typeof value === 'string') {
    stats.string = true;
    if (value.length > LONG_TEXT) stats.longText = true;
  } else if (typeof value === 'number') {
    stats.number = true;
    if (!Number.isInteger(value)) stats.fraction = true;
    stats.min = Math.min(stats.min, value);
    stats.max = Math.max(stats.max, value);
  } else if (typeof value === 'boolean') stats.boolean = true;
  else stats.error = true;
};

const sharedItemsAttributes = (stats: FieldStats): string => {
  const kinds = [stats.string, stats.number, stats.date, stats.boolean, stats.error].filter(
    Boolean
  ).length;
  const onlyDates = !!stats.date && kinds === 1;
  return (
    (stats.string || stats.blank ? '' : ' containsSemiMixedTypes="0"') +
    (onlyDates ? ' containsNonDate="0"' : '') +
    (stats.date ? ' containsDate="1"' : '') +
    (stats.string ? '' : ' containsString="0"') +
    (stats.blank ? ' containsBlank="1"' : '') +
    (kinds > 1 ? ' containsMixedTypes="1"' : '') +
    (stats.number
      ? ` containsNumber="1"${stats.fraction ? '' : ' containsInteger="1"'} minValue="${stats.min}" maxValue="${stats.max}"`
      : '') +
    (stats.minDate && stats.maxDate
      ? ` minDate="${localIso(stats.minDate)}" maxDate="${localIso(stats.maxDate)}"`
      : '') +
    (stats.longText ? ' longText="1"' : '')
  );
};

const newAccumulator = (): Accumulator => ({
  count: 0,
  numbers: 0,
  sum: 0,
  product: 1,
  min: Infinity,
  max: -Infinity,
  mean: 0,
  squares: 0,
});

const accumulate = (accumulator: Accumulator, value: PivotValue): void => {
  if (value === null) return;
  accumulator.count++;
  if (typeof value === 'object' && !(value instanceof Date)) {
    accumulator.error ??= value.error;
    return;
  }
  const number = numberOf(value);
  if (number === undefined) return;
  accumulator.numbers++;
  accumulator.sum += number;
  accumulator.product *= number;
  accumulator.min = Math.min(accumulator.min, number);
  accumulator.max = Math.max(accumulator.max, number);
  const delta = number - accumulator.mean;
  accumulator.mean += delta / accumulator.numbers;
  accumulator.squares += delta * (number - accumulator.mean);
};

const summarizeWith = (accumulator: Accumulator, summarize: PivotSummarize): CellValue => {
  const { count, numbers, error } = accumulator;
  if (count === 0) return null;
  if (error && summarize !== 'count' && summarize !== 'countNums') return { error };
  const variance = (sample: boolean) =>
    numbers > (sample ? 1 : 0) ? accumulator.squares / (numbers - (sample ? 1 : 0)) : undefined;
  switch (summarize) {
    case 'count':
      return count;
    case 'countNums':
      return numbers;
    case 'average':
      return numbers ? accumulator.sum / numbers : DIVIDE_BY_ZERO;
    case 'max':
      return numbers ? accumulator.max : 0;
    case 'min':
      return numbers ? accumulator.min : 0;
    case 'product':
      return numbers ? accumulator.product : 0;
    case 'var':
    case 'varp':
      return variance(summarize === 'var') ?? DIVIDE_BY_ZERO;
    case 'stdDev':
    case 'stdDevp': {
      const value = variance(summarize === 'stdDev');
      return value === undefined ? DIVIDE_BY_ZERO : Math.sqrt(value);
    }
    default:
      return accumulator.sum;
  }
};

const commonPrefix = (a: number[], b: number[]): number => {
  let length = 0;
  while (length < a.length && length < b.length && a[length] === b[length]) length++;
  return length;
};

const repeatCounts = (entries: AxisEntry[]): number[] => {
  let previous: number[] = [];
  return entries.map(entry => {
    const repeated = Math.max(
      0,
      Math.min(commonPrefix(previous, entry.path), entry.path.length - 1)
    );
    previous = entry.path;
    return repeated;
  });
};

const comparePaths = (a: number[], b: number[]): number => {
  const shared = commonPrefix(a, b);
  return shared === a.length ? a.length - b.length : a[shared] - b[shared];
};

const distinctPaths = (paths: Map<string, number[]>): number[][] =>
  [...paths.values()].sort(comparePaths);

const rowAxis = (paths: Map<string, number[]>, grand: boolean): AxisEntry[] => {
  const entries: AxisEntry[] = [];
  let previous: number[] = [];
  for (const path of distinctPaths(paths)) {
    for (let depth = commonPrefix(previous, path) + 1; depth <= path.length; depth++) {
      const prefix = path.slice(0, depth);
      entries.push({ path: prefix, key: prefix.join(','), data: 0 });
    }
    previous = path;
  }
  if (grand) entries.push({ kind: 'grand', path: [0], key: '', data: 0 });
  return entries;
};

const columnAxis = (
  paths: Map<string, number[]>,
  levels: number,
  dataCount: number,
  grand: boolean
): AxisEntry[] => {
  const entries: AxisEntry[] = [];
  const perData = (make: (data: number) => AxisEntry) => {
    for (let data = 0; data < dataCount; data++) entries.push(make(data));
  };
  const subtotals = (previous: number[], from: number) => {
    for (let level = levels - 2; level >= from; level--) {
      const prefix = previous.slice(0, level + 1);
      perData(data => ({ kind: 'default', path: prefix, key: prefix.join(','), data }));
    }
  };
  let previous: number[] | undefined;
  for (const path of levels ? distinctPaths(paths) : [[]]) {
    if (previous) subtotals(previous, commonPrefix(previous, path));
    perData(data => ({
      path: dataCount > 1 ? [...path, data] : path,
      key: path.join(','),
      data,
    }));
    previous = path;
  }
  if (previous && levels) subtotals(previous, 0);
  if (grand && levels) {
    perData(data => ({ kind: 'grand', path: [data], key: '', data }));
  }
  return entries;
};

const axisItemsXml = (tag: string, entries: AxisEntry[]): string => {
  const repeats = repeatCounts(entries);
  return `<${tag} count="${entries.length}">${entries
    .map((entry, index) => {
      const xs = entry.path
        .slice(repeats[index])
        .map(value => (value ? `<x v="${value}"/>` : '<x/>'))
        .join('');
      const attributes =
        (entry.kind ? ` t="${entry.kind}"` : '') +
        (repeats[index] ? ` r="${repeats[index]}"` : '') +
        (entry.data ? ` i="${entry.data}"` : '');
      return xs ? `<i${attributes}>${xs}</i>` : `<i${attributes}/>`;
    })
    .join('')}</${tag}>`;
};

const overlaps = (a: CellRange, b: CellRange): boolean =>
  a.start.row <= b.end.row &&
  b.start.row <= a.end.row &&
  a.start.col <= b.end.col &&
  b.start.col <= a.end.col;

const fieldListOf = (name: string, label: string, list: unknown, required: boolean): string[] => {
  if (list === undefined && !required) return [];
  if (
    !Array.isArray(list) ||
    (required && list.length === 0) ||
    list.some(field => typeof field !== 'string' || field === '')
  ) {
    throw invalidInput(
      `${label} of pivot table "${name}" must be ${required ? 'a non-empty' : 'an'} array of field names`
    );
  }
  return [...list];
};

const checkedValues = (name: string, values: unknown): PivotTableDefinition['values'] => {
  if (!Array.isArray(values) || values.length === 0) {
    throw invalidInput(`Pivot table "${name}" needs at least one entry in values`);
  }
  const seen = new Set<string>();
  return values.map(value => {
    const { field, summarize = 'sum', name: caption, numberFormat } = value ?? {};
    if (typeof field !== 'string' || field === '') {
      throw invalidInput(`Each value of pivot table "${name}" needs a field`);
    }
    if (!Object.hasOwn(PIVOT_SUMMARIZE_LABELS, summarize)) {
      throw invalidInput(
        `Unknown summarize "${String(summarize)}" in pivot table "${name}": use ${Object.keys(PIVOT_SUMMARIZE_LABELS).join(', ')}`
      );
    }
    if (
      caption !== undefined &&
      (typeof caption !== 'string' || !caption.trim() || caption.length > MAX_NAME_LENGTH)
    ) {
      throw invalidInput(`A value name in pivot table "${name}" must be 1 to 255 characters`);
    }
    if (numberFormat !== undefined && (typeof numberFormat !== 'string' || numberFormat === '')) {
      throw invalidInput(`numberFormat of a value in pivot table "${name}" must be a format code`);
    }
    const resolved =
      caption ?? `${PIVOT_SUMMARIZE_LABELS[summarize as PivotSummarize]} of ${field}`;
    const key = resolved.toLowerCase();
    if (seen.has(key))
      throw invalidInput(`Pivot table "${name}" has two values named "${resolved}"`);
    seen.add(key);
    return {
      field,
      summarize: summarize as PivotSummarize,
      name: resolved,
      ...(numberFormat === undefined ? {} : { numberFormat }),
    };
  });
};

const definitionOf = (options: PivotTableOptions): PivotTableDefinition => {
  const settings = options ?? ({} as PivotTableOptions);
  const { name, source, target, style, showGrandTotals } = settings;
  if (typeof name !== 'string' || !name.trim() || name.length > MAX_NAME_LENGTH) {
    throw invalidInput('A pivot table needs a name of 1 to 255 characters');
  }
  const location = typeof source === 'string' ? splitSheetReference(source) : undefined;
  if (!location) {
    throw invalidInput(
      `The source of pivot table "${name}" must be a range on a named sheet, such as Data!A1:D100`
    );
  }
  const sourceRange = parseRange(location.range);
  if (sourceRange.end.row === sourceRange.start.row) {
    throw invalidInput(
      `The source of pivot table "${name}" needs a header row and at least one row of data`
    );
  }
  const targetRange = parseRange(String(target));
  if (
    targetRange.start.row !== targetRange.end.row ||
    targetRange.start.col !== targetRange.end.col
  ) {
    throw invalidInput(`The target of pivot table "${name}" must be one cell, not ${target}`);
  }
  const rows = fieldListOf(name, 'rows', settings.rows, true);
  const columns = fieldListOf(name, 'columns', settings.columns, false);
  const filters = fieldListOf(name, 'filters', settings.filters, false);
  const placed = new Set<string>();
  for (const field of [...rows, ...columns, ...filters]) {
    if (placed.has(field)) {
      throw invalidInput(
        `Field "${field}" is used twice in the rows, columns and filters of pivot table "${name}"`
      );
    }
    placed.add(field);
  }
  if (style !== undefined && !isPivotStyle(style)) {
    throw invalidInput(
      `Unknown pivot table style "${String(style)}": use PivotStyleLight1-28, PivotStyleMedium1-28 or PivotStyleDark1-28`
    );
  }
  if (showGrandTotals !== undefined && typeof showGrandTotals !== 'boolean') {
    throw invalidInput(`showGrandTotals of pivot table "${name}" must be true or false`);
  }
  return {
    name,
    source: `${quoteSheetName(location.sheet)}!${formatRange(sourceRange)}`,
    target: formatRange(targetRange),
    rows,
    columns,
    values: checkedValues(name, settings.values),
    filters,
    ...(style === undefined || style === DEFAULT_PIVOT_STYLE ? {} : { style }),
    ...(showGrandTotals === false ? { showGrandTotals } : {}),
  };
};

const buildCache = (definition: PivotTableDefinition, workbook: PivotSourceWorkbook) => {
  const { name } = definition;
  const location = splitSheetReference(definition.source) as { sheet: string; range: string };
  const sheetIndex = workbook.names.findIndex(
    sheetName => sheetName.toLowerCase() === location.sheet.toLowerCase()
  );
  if (sheetIndex === -1) {
    throw invalidInput(
      `Pivot table "${name}" reads from sheet "${location.sheet}", which this workbook does not have`
    );
  }
  const range = parseRange(location.range);
  const data = workbook.sheets[sheetIndex].data ?? [];
  const headers: string[] = [];
  for (let col = range.start.col; col <= range.end.col; col++) {
    const header = pivotValueOf(data[range.start.row]?.[col]);
    const at = formatRange({
      start: { row: range.start.row, col },
      end: { row: range.start.row, col },
    });
    if (typeof header !== 'string' || !header.trim()) {
      throw invalidInput(`Pivot table "${name}" needs a text header in ${location.sheet}!${at}`);
    }
    if (headers.some(other => other.toLowerCase() === header.toLowerCase())) {
      throw invalidInput(`The source of pivot table "${name}" has two columns named "${header}"`);
    }
    headers.push(header);
  }
  const fieldIndex = (field: string): number => {
    const index = headers.indexOf(field);
    if (index === -1) {
      throw invalidInput(
        `Pivot table "${name}" has no field "${field}": its source header has ${headers.map(header => `"${header}"`).join(', ')}`
      );
    }
    return index;
  };
  const rows = definition.rows.map(fieldIndex);
  const columns = definition.columns.map(fieldIndex);
  const filters = definition.filters.map(fieldIndex);
  const values = definition.values.map(value => {
    if (headers.some(header => header.toLowerCase() === value.name.toLowerCase())) {
      throw invalidInput(
        `The value name "${value.name}" in pivot table "${name}" is also a field name; give the value another name`
      );
    }
    return { ...value, field: fieldIndex(value.field) };
  });

  const records: PivotValue[][] = [];
  for (let row = range.start.row + 1; row <= range.end.row; row++) {
    const record: PivotValue[] = [];
    for (let col = range.start.col; col <= range.end.col; col++) {
      record.push(pivotValueOf(data[row]?.[col]));
    }
    records.push(record);
  }

  const axes = new Set([...rows, ...columns, ...filters]);
  const itemIndexes: number[][] = records.map(() => []);
  const fields: CacheField[] = headers.map((header, index) => {
    const stats: FieldStats = { min: Infinity, max: -Infinity };
    const items: PivotValue[] = [];
    const seen = new Map<string, number>();
    records.forEach((record, recordIndex) => {
      const value = record[index];
      trackValue(stats, value);
      const key = itemKey(value);
      let item = seen.get(key);
      if (item === undefined) {
        item = items.push(value) - 1;
        seen.set(key, item);
      }
      itemIndexes[recordIndex][index] = item;
    });
    const listed = axes.has(index) || !!(stats.string || stats.boolean || stats.error);
    return { name: header, stats, items, listed };
  });

  const order = fields.map(({ items }, index) =>
    axes.has(index)
      ? items.map((_, item) => item).sort((a, b) => compareValues(items[a], items[b]))
      : []
  );

  return {
    sourceSheet: workbook.names[sheetIndex],
    sourceRef: formatRange(range),
    fields,
    records,
    itemIndexes,
    rows,
    columns,
    filters,
    values,
    order,
  };
};

const layoutPivotTable = (
  definition: PivotTableDefinition,
  workbook: PivotSourceWorkbook,
  write: (row: number, col: number, value: CellValue, style?: CellStyle) => void
): PivotLayout => {
  const cache = buildCache(definition, workbook);
  const { fields, records, itemIndexes, rows, columns, filters, values, order } = cache;
  const positions = order.map(sorted => {
    const position: number[] = [];
    sorted.forEach((item, index) => {
      position[item] = index;
    });
    return position;
  });

  const totals = new Map<string, Accumulator[]>();
  const rowPaths = new Map<string, number[]>();
  const colPaths = new Map<string, number[]>();
  records.forEach((record, recordIndex) => {
    const positionIn = (field: number) => positions[field][itemIndexes[recordIndex][field]];
    const rowPath = rows.map(positionIn);
    const colPath = columns.map(positionIn);
    rowPaths.set(rowPath.join(','), rowPath);
    colPaths.set(colPath.join(','), colPath);
    for (let rowDepth = 0; rowDepth <= rowPath.length; rowDepth++) {
      for (let colDepth = 0; colDepth <= colPath.length; colDepth++) {
        const key = `${rowPath.slice(0, rowDepth).join(',')}|${colPath.slice(0, colDepth).join(',')}`;
        const accumulators = totals.get(key) ?? values.map(newAccumulator);
        totals.set(key, accumulators);
        values.forEach((value, index) => accumulate(accumulators[index], record[value.field]));
      }
    }
  });

  const grand = definition.showGrandTotals !== false;
  const dataCount = values.length;
  const rowEntries = rowAxis(rowPaths, grand);
  const colEntries = columnAxis(colPaths, columns.length, dataCount, grand);
  const levels = columns.length + (dataCount > 1 ? 1 : 0);
  const headerRows = levels === 0 || columns.length === 0 ? 1 : 1 + levels;
  const firstHeaderRow = columns.length === 0 && dataCount > 1 ? 0 : 1;
  const target = parseRange(definition.target).start;
  const top = target.row + (filters.length ? filters.length + 1 : 0);
  const end: CellCoord = {
    row: top + headerRows + rowEntries.length - 1,
    col: target.col + colEntries.length,
  };
  if (end.row >= EXCEL_LIMITS.MAX_ROWS || end.col >= EXCEL_LIMITS.MAX_COLS) {
    throw invalidInput(
      `Pivot table "${definition.name}" does not fit on the sheet from ${definition.target}`
    );
  }

  const itemLabel = (field: number, position: number): PivotValue =>
    fields[field].items[order[field][position]];

  filters.forEach((field, index) => {
    write(target.row + index, target.col, fields[field].name);
    write(target.row + index, target.col + 1, '(All)');
  });

  const at = (row: number, col: number, value: CellValue, style?: CellStyle) =>
    write(top + row, target.col + col, value, style);
  if (levels === 0 || columns.length === 0) {
    at(0, 0, 'Row Labels');
    if (levels === 0) at(0, 1, values[0].name);
  } else {
    if (dataCount === 1) at(0, 0, values[0].name);
    at(0, 1, 'Column Labels');
    at(headerRows - 1, 0, 'Row Labels');
  }

  const repeats = repeatCounts(colEntries);
  colEntries.forEach((entry, index) => {
    const col = index + 1;
    const dataName = values[entry.data].name;
    if (entry.kind === 'grand') {
      at(1, col, dataCount > 1 ? `Total ${dataName}` : 'Grand Total');
    } else if (entry.kind === 'default') {
      const level = entry.path.length - 1;
      const text = labelText(itemLabel(columns[level], entry.path[level]));
      at(1 + level, col, dataCount > 1 ? `${text} ${dataName}` : `${text} Total`);
    } else {
      for (let level = repeats[index]; level < entry.path.length; level++) {
        const value =
          level < columns.length
            ? label(itemLabel(columns[level], entry.path[level]))
            : values[entry.path[level]].name;
        at(firstHeaderRow + level, col, value);
      }
    }
  });

  rowEntries.forEach((rowEntry, index) => {
    const row = headerRows + index;
    const depth = rowEntry.path.length - 1;
    at(
      row,
      0,
      rowEntry.kind ? 'Grand Total' : label(itemLabel(rows[depth], rowEntry.path[depth])),
      rowEntry.kind || depth === 0 ? undefined : { indent: depth }
    );
    colEntries.forEach((colEntry, colIndex) => {
      const accumulator = totals.get(`${rowEntry.key}|${colEntry.key}`)?.[colEntry.data];
      if (!accumulator) return;
      const { summarize, numberFormat } = values[colEntry.data];
      at(
        row,
        colIndex + 1,
        summarizeWith(accumulator, summarize),
        numberFormat === undefined ? undefined : { numberFormat }
      );
    });
  });

  return {
    ...cache,
    definition,
    values,
    rowEntries,
    colEntries,
    location: formatRange({ start: { row: top, col: target.col }, end }),
    firstHeaderRow,
    firstDataRow: headerRows,
  };
};

const isEmpty = (value: CellValue): boolean => value === null || value === undefined;

export interface PivotHostSheet {
  readonly data?: CellValue[][];
  readonly styles?: Record<string, CellStyle>;
  readonly mergeCells?: readonly string[];
  readonly tables?: ReadonlyArray<{
    readonly table: { readonly range: string; readonly name: string };
  }>;
  readonly options?: { readonly autoFilter?: { readonly range: string } };
}

export interface PivotSourceWorkbook {
  readonly names: readonly string[];
  readonly sheets: ReadonlyArray<{ readonly data?: CellValue[][] }>;
  readonly styles?: AttachmentWorkbook['styles'];
}

export const renderPivotTables = (
  definitions: readonly PivotTableDefinition[],
  sheet: PivotHostSheet,
  workbook: PivotSourceWorkbook
): { data: CellValue[][]; styles: Record<string, CellStyle>; layouts: PivotLayout[] } => {
  const source = sheet.data ?? [];
  const data = source.slice();
  const styles: Record<string, CellStyle> = { ...sheet.styles };
  const names = new Set<string>();
  const placed: Array<[CellRange, string]> = [
    ...(sheet.mergeCells ?? []).map(
      range => [parseRange(range), `merged cells ${range}`] as [CellRange, string]
    ),
    ...(sheet.tables ?? []).map(
      ({ table }) => [parseRange(table.range), `table "${table.name}"`] as [CellRange, string]
    ),
    ...(sheet.options?.autoFilter
      ? [
          [parseRange(sheet.options.autoFilter.range), 'the sheet autoFilter'] as [
            CellRange,
            string,
          ],
        ]
      : []),
  ];

  const layouts = definitions.map(definition => {
    const key = definition.name.toLowerCase();
    if (names.has(key))
      throw invalidInput(`Two pivot tables on one sheet are named "${definition.name}"`);
    names.add(key);
    const written: Array<[number, number, CellValue, CellStyle | undefined]> = [];
    const layout = layoutPivotTable(definition, workbook, (row, col, value, style) =>
      written.push([row, col, value, style])
    );
    const area: CellRange = {
      start: parseRange(definition.target).start,
      end: parseRange(layout.location).end,
    };
    for (const [other, what] of placed) {
      if (overlaps(other, area)) {
        throw invalidInput(
          `Pivot table "${definition.name}" at ${formatRange(area)} overlaps ${what}`
        );
      }
    }
    for (let row = area.start.row; row <= area.end.row; row++) {
      for (let col = area.start.col; col <= area.end.col; col++) {
        if (!isEmpty(source[row]?.[col])) {
          throw invalidInput(
            `Pivot table "${definition.name}" needs ${formatRange(area)} empty, but ${formatRange({ start: { row, col }, end: { row, col } })} holds a value`
          );
        }
      }
    }
    placed.push([area, `pivot table "${definition.name}"`]);
    for (const [row, col, value, style] of written) {
      const cells = (data[row] =
        data[row] === source[row] ? [...(source[row] ?? [])] : (data[row] ?? []));
      cells[col] = value;
      if (style) styles[`${row}-${col}`] = style;
    }
    return layout;
  });
  return { data, styles, layouts };
};

const cacheDefinitionXml = (layout: PivotLayout): string =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<pivotCacheDefinition xmlns="${XML_NS.spreadsheetml}" xmlns:r="${XML_NS.relationships}" r:id="rId1" refreshOnLoad="1" ${PIVOT_VERSIONS} recordCount="${layout.records.length}"><cacheSource type="worksheet"><worksheetSource ref="${layout.sourceRef}" sheet="${attribute(layout.sourceSheet)}"/></cacheSource><cacheFields count="${layout.fields.length}">${layout.fields
    .map(
      field =>
        `<cacheField name="${attribute(field.name)}" numFmtId="${field.stats.date && !field.stats.number ? DATE_NUM_FMT_ID : 0}"><sharedItems${sharedItemsAttributes(field.stats)}${
          field.listed
            ? ` count="${field.items.length}">${field.items.map(itemXml).join('')}</sharedItems>`
            : '/>'
        }</cacheField>`
    )
    .join('')}</cacheFields></pivotCacheDefinition>`;

const cacheRecordsXml = ({ fields, records, itemIndexes }: PivotLayout): string =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<pivotCacheRecords xmlns="${XML_NS.spreadsheetml}" xmlns:r="${XML_NS.relationships}" count="${records.length}">${records
    .map(
      (record, recordIndex) =>
        `<r>${record
          .map((value, index) =>
            fields[index].listed ? `<x v="${itemIndexes[recordIndex][index]}"/>` : itemXml(value)
          )
          .join('')}</r>`
    )
    .join('')}</pivotCacheRecords>`;

const pivotTableXml = (
  layout: PivotLayout,
  cacheId: number,
  numFmtIds: Array<number | undefined>
): string => {
  const { definition, fields, rows, columns, filters, values, order } = layout;
  const axisOf = (field: number): string | undefined =>
    rows.includes(field)
      ? 'axisRow'
      : columns.includes(field)
        ? 'axisCol'
        : filters.includes(field)
          ? 'axisPage'
          : undefined;
  const pivotFields = fields
    .map((_, field) => {
      const axis = axisOf(field);
      const attributes =
        (axis ? ` axis="${axis}"` : '') +
        (values.some(value => value.field === field) ? ' dataField="1"' : '') +
        ' showAll="0"';
      const sorted = order[field];
      return axis
        ? `<pivotField${attributes}><items count="${sorted.length + 1}">${sorted
            .map(item => `<item x="${item}"/>`)
            .join('')}<item t="default"/></items></pivotField>`
        : `<pivotField${attributes}/>`;
    })
    .join('');
  const fieldList = (tag: string, list: number[]) =>
    `<${tag} count="${list.length}">${list.map(field => `<field x="${field}"/>`).join('')}</${tag}>`;
  const colFields = values.length > 1 ? [...columns, -2] : columns;
  const grandTotals =
    definition.showGrandTotals === false ? ' rowGrandTotals="0" colGrandTotals="0"' : '';
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<pivotTableDefinition xmlns="${XML_NS.spreadsheetml}" name="${attribute(definition.name)}" cacheId="${cacheId}" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="1" dataCaption="Values"${grandTotals} updatedVersion="6" minRefreshableVersion="3" useAutoFormatting="1" itemPrintTitles="1" createdVersion="6" indent="0" outline="1" outlineData="1" multipleFieldFilters="0"><location ref="${layout.location}" firstHeaderRow="${layout.firstHeaderRow}" firstDataRow="${layout.firstDataRow}" firstDataCol="1"${filters.length ? ` rowPageCount="${filters.length}" colPageCount="1"` : ''}/><pivotFields count="${fields.length}">${pivotFields}</pivotFields>${fieldList('rowFields', rows)}${axisItemsXml('rowItems', layout.rowEntries)}${colFields.length ? fieldList('colFields', colFields) : ''}${axisItemsXml('colItems', layout.colEntries)}${
    filters.length
      ? `<pageFields count="${filters.length}">${filters.map(field => `<pageField fld="${field}" hier="-1"/>`).join('')}</pageFields>`
      : ''
  }<dataFields count="${values.length}">${values
    .map(
      (value, index) =>
        `<dataField name="${attribute(value.name)}" fld="${value.field}"${value.summarize === 'sum' ? '' : ` subtotal="${value.summarize}"`} baseField="0" baseItem="0"${numFmtIds[index] === undefined ? '' : ` numFmtId="${numFmtIds[index]}"`}/>`
    )
    .join(
      ''
    )}</dataFields><pivotTableStyleInfo name="${definition.style ?? DEFAULT_PIVOT_STYLE}" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/></pivotTableDefinition>`;
};

const relationshipsXml = (type: string, target: string): string =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${XML_NS.main_rel}"><Relationship Id="rId1" Type="${RELATIONSHIPS}${type}" Target="${target}"/></Relationships>`;

const addPivotCache = (files: PackageFiles, cacheId: number, number: number): void => {
  const id = addWorkbookRelationship(
    files,
    `${RELATIONSHIPS}pivotCacheDefinition`,
    `pivotCache/pivotCacheDefinition${number}.xml`
  );
  const entry = `<pivotCache cacheId="${cacheId}" r:id="${id}"/>`;
  const workbook = String(files['xl/workbook.xml']);
  files['xl/workbook.xml'] = workbook.includes('</pivotCaches>')
    ? workbook.replace('</pivotCaches>', `${entry}</pivotCaches>`)
    : workbook.replace('</workbook>', `  <pivotCaches>${entry}</pivotCaches>\n</workbook>`);
};

const pivotTablePackage: AttachmentPackage<SheetPivotTable> = {
  prepare: (items, counters, sheet, workbook = { names: [], sheets: [] }) => {
    const { data, styles, layouts } = renderPivotTables(
      items.map(item => item.pivotTable),
      sheet,
      workbook
    );
    const numbers = layouts.map(() => nextNumber(counters, 'pivotTable'));
    const parts = layouts.flatMap((layout, index) => {
      const number = numbers[index];
      const numFmtIds = layout.values.map(value =>
        value.numberFormat === undefined
          ? undefined
          : workbook.styles?.getNumFmtId(value.numberFormat)
      );
      return [
        [`xl/pivotCache/pivotCacheDefinition${number}.xml`, cacheDefinitionXml(layout)],
        [`xl/pivotCache/pivotCacheRecords${number}.xml`, cacheRecordsXml(layout)],
        [
          `xl/pivotCache/_rels/pivotCacheDefinition${number}.xml.rels`,
          relationshipsXml('pivotCacheRecords', `pivotCacheRecords${number}.xml`),
        ],
        [`xl/pivotTables/pivotTable${number}.xml`, pivotTableXml(layout, number, numFmtIds)],
        [
          `xl/pivotTables/_rels/pivotTable${number}.xml.rels`,
          relationshipsXml(
            'pivotCacheDefinition',
            `../pivotCache/pivotCacheDefinition${number}.xml`
          ),
        ],
      ] as const;
    });
    return {
      parts,
      overrides: numbers.flatMap(
        number =>
          [
            [
              `xl/pivotCache/pivotCacheDefinition${number}.xml`,
              `${CONTENT_TYPES}pivotCacheDefinition+xml`,
            ],
            [
              `xl/pivotCache/pivotCacheRecords${number}.xml`,
              `${CONTENT_TYPES}pivotCacheRecords+xml`,
            ],
            [`xl/pivotTables/pivotTable${number}.xml`, `${CONTENT_TYPES}pivotTable+xml`],
          ] as const
      ),
      relationships: numbers.map(
        number => [`${RELATIONSHIPS}pivotTable`, `../pivotTables/pivotTable${number}.xml`] as const
      ),
      sheetXml: () => '',
      data,
      styles,
      finish: files => numbers.forEach(number => addPivotCache(files, number, number)),
    };
  },
};

export const pivotTable = (options: PivotTableOptions): SheetPivotTable => ({
  pivotTable: definitionOf(options),
  pivotTablePackage,
});
