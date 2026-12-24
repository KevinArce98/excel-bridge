import { invalidInput } from '../core/errors';
import { coordinateToIndex, indexToCoordinate, parseRange, quoteSheetName } from '../core/cell-ref';
import { splitSheetReference } from '../core/rule-names';
import { normalizeSqref } from '../core/sqref';
import {
  isSameSheet,
  lastIndexOf,
  shiftFormula,
  shiftIndex,
  shiftRangeText,
  shiftSqref,
  translateFormula,
} from '../core/shift';
import type { GridAxis, GridShift } from '../core/shift';
import { rangeOf } from '../reader/images';
import type { ImageAnchorPoint } from '../reader/images';
import type {
  CellValue,
  ConditionalFormat,
  ConditionalFormatValue,
  DefinedNameInput,
  FormulaCell,
  Hyperlink,
  PageSetup,
  TableDefinition,
} from '../core/types';
import type { WorkbookSheet } from './model';
import type { WorkbookChartsPart } from './parts';

const REMOVED = '#REF!';

type ChartShift = WorkbookChartsPart['shift'];

const isFormulaCell = (value: CellValue): value is FormulaCell =>
  typeof value === 'object' &&
  value !== null &&
  !(value instanceof Date) &&
  typeof (value as FormulaCell).formula === 'string';

const hasValue = (value: CellValue): boolean => value !== null && value !== undefined;

const withoutDuplicate = (shift: GridShift): GridShift => ({ ...shift, duplicate: false });

const firstRowOf = (sqref: string): number => parseRange(sqref.trim().split(/\s+/)[0]).start.row;

const ruleAt = (shift: GridShift, row: number): GridShift =>
  shift.duplicate && row === shift.index - 1 ? withoutDuplicate(shift) : shift;

const remap = <T>(items: T[], target: (index: number) => number | undefined): T[] => {
  const moved: T[] = [];
  items.forEach((item, index) => {
    const to = target(index);
    if (to !== undefined) moved[to] = item;
  });
  return moved;
};

const remapInPlace = <T>(items: T[], target: (index: number) => number | undefined): void => {
  const moved = remap(items, target);
  items.length = 0;
  moved.forEach((item, index) => {
    items[index] = item;
  });
};

const remapRecord = <T>(
  record: Record<number, T>,
  target: (index: number) => number | undefined
): Record<number, T> => {
  const moved: Record<number, T> = {};
  for (const [key, value] of Object.entries(record)) {
    const to = target(Number(key));
    if (to !== undefined) moved[to] = value;
  }
  return moved;
};

const remapSet = (members: Set<number>, target: (index: number) => number | undefined) =>
  new Set([...members].flatMap(index => target(index) ?? []));

const splitStyleKey = (key: string): [number, number] => {
  const [row, col] = key.split('-').map(Number);
  return [row, col];
};

export const checkLines = (axis: GridAxis, index: number, count: number, reserved = 0): void => {
  const limit = lastIndexOf(axis) + 1;
  const label = axis === 'row' ? 'Row' : 'Column';
  if (!Number.isInteger(index) || index < 0 || index + reserved >= limit) {
    throw invalidInput(
      `${label} index ${index} must be a whole number from 0 to ${limit - 1 - reserved}`
    );
  }
  if (!Number.isInteger(count) || count < 1 || index + reserved + count > limit) {
    throw invalidInput(
      `Count ${count} must be a whole number from 1 to ${limit - index - reserved}`
    );
  }
};

const checkRoom = (sheet: WorkbookSheet, shift: GridShift): void => {
  const firstLost = lastIndexOf(shift.axis) + 1 - shift.count;
  const byRow = shift.axis === 'row';
  const lost = (row: number, col: number) => (byRow ? row : col) >= firstLost;
  const valueLost = byRow
    ? sheet.data.slice(firstLost).some(row => row?.some(hasValue))
    : sheet.data.some(row => row?.slice(firstLost).some(hasValue));
  const styleLost = Object.keys(sheet.styles).some(key => lost(...splitStyleKey(key)));
  if (valueLost || styleLost) {
    const edge = byRow ? `row ${firstLost + shift.count}` : `column ${firstLost + shift.count}`;
    throw invalidInput(
      `Inserting into "${sheet.name}" would push cells past ${edge}, the last one`
    );
  }
};

const shiftCellFormulas = (sheet: WorkbookSheet, shift: GridShift): void => {
  const edited = isSameSheet(sheet.name, shift.sheet);
  sheet.data.forEach((row, rowIndex) => {
    let updated: CellValue[] | undefined;
    row?.forEach((value, col) => {
      if (!isFormulaCell(value) || (!edited && !value.formula.includes('!'))) return;
      const rule = edited ? ruleAt(shift, rowIndex) : shift;
      const formula = shiftFormula(value.formula, rule, sheet.name);
      if (formula === value.formula) return;
      updated ??= row.slice();
      updated[col] = { ...value, formula };
    });
    if (updated) sheet.data[rowIndex] = updated;
  });
};

const shiftRuleValue = (
  value: ConditionalFormatValue,
  shift: GridShift,
  host: string
): ConditionalFormatValue =>
  typeof value === 'object' && value !== null
    ? { formula: shiftFormula(value.formula, shift, host) }
    : value;

const shiftConditionalFormat = (
  format: ConditionalFormat,
  range: string,
  shift: GridShift,
  host: string
): ConditionalFormat => {
  switch (format.type) {
    case 'expression':
      return { ...format, range, formula: shiftFormula(format.formula, shift, host) };
    case 'cellValue':
      return {
        ...format,
        range,
        value: shiftRuleValue(format.value, shift, host),
        ...(format.value2 !== undefined
          ? { value2: shiftRuleValue(format.value2, shift, host) }
          : {}),
      };
    default:
      return { ...format, range };
  }
};

const shiftHyperlink = (link: Hyperlink, range: string, shift: GridShift, host: string) =>
  link.location === undefined
    ? { ...link, range }
    : { ...link, range, location: shiftFormula(link.location, shift, host) };

const shiftTableFormulas = (
  entry: TableDefinition,
  shift: GridShift,
  host: string
): TableDefinition => {
  const shiftValues = <T>(record: Record<string, T>, update: (value: T) => T) =>
    Object.fromEntries(Object.entries(record).map(([key, value]) => [key, update(value)]));
  return {
    ...entry,
    ...(entry.calculatedColumns
      ? {
          calculatedColumns: shiftValues(entry.calculatedColumns, formula =>
            shiftFormula(formula, shift, host)
          ),
        }
      : {}),
    ...(entry.totalsRow
      ? {
          totalsRow: shiftValues(entry.totalsRow, total =>
            typeof total === 'object' && 'formula' in total
              ? { formula: shiftFormula(total.formula, shift, host) }
              : total
          ),
        }
      : {}),
  };
};

const shiftRules = (sheet: WorkbookSheet, shift: GridShift): void => {
  const edited = isSameSheet(sheet.name, shift.sheet);
  const host = sheet.name;
  const area = (range: string) => (edited ? shiftSqref(range, shift) : range);
  const ruleFor = (range: string) => (edited ? ruleAt(shift, firstRowOf(range)) : shift);

  sheet.validations = sheet.validations.flatMap(validation => {
    const range = area(validation.range);
    if (range === undefined) return [];
    const rule = ruleFor(validation.range);
    return [
      {
        ...validation,
        range,
        ...(validation.formula1 !== undefined
          ? { formula1: shiftFormula(validation.formula1, rule, host) }
          : {}),
        ...(validation.formula2 !== undefined
          ? { formula2: shiftFormula(validation.formula2, rule, host) }
          : {}),
      },
    ];
  });

  sheet.conditionalFormats = sheet.conditionalFormats.flatMap(format => {
    const range = area(format.range);
    if (range === undefined) return [];
    const rule = ruleFor(format.range);
    return [shiftConditionalFormat(format, range, rule, host)];
  });

  const plain = withoutDuplicate(shift);
  sheet.tables = sheet.tables.map(entry => shiftTableFormulas(entry, plain, host));
  sheet.hyperlinks = sheet.hyperlinks.flatMap(link => {
    const range = edited ? shiftRangeText(link.range, plain) : link.range;
    return range === undefined ? [] : [shiftHyperlink(link, range, plain, host) as Hyperlink];
  });
};

const shiftPrintSetup = (setup: PageSetup, shift: GridShift): PageSetup => {
  const next = { ...setup };
  const titles = shift.axis === 'row' ? 'printTitleRows' : 'printTitleColumns';
  if (setup.printArea !== undefined) {
    const ranges = shiftFormula(setup.printArea, shift, shift.sheet)
      .split(',')
      .filter(range => range !== REMOVED);
    if (ranges.length) next.printArea = ranges.join(',');
    else delete next.printArea;
  }
  const span = setup[titles];
  if (span !== undefined) {
    const moved = shiftFormula(span, shift, shift.sheet);
    if (moved === REMOVED) delete next[titles];
    else next[titles] = moved;
  }
  return next;
};

const movePoint = (point: ImageAnchorPoint, shift: GridShift): ImageAnchorPoint | undefined => {
  const moved = shiftIndex(point[shift.axis], shift);
  return moved === undefined ? undefined : { ...point, [shift.axis]: moved };
};

const deletionEdge = (point: ImageAnchorPoint, shift: GridShift): ImageAnchorPoint =>
  shift.axis === 'row'
    ? { ...point, row: shift.index, rowOffset: 0 }
    : { ...point, col: shift.index, colOffset: 0 };

interface Anchored {
  range: string;
  from: ImageAnchorPoint;
  to?: ImageAnchorPoint;
}

const moveImage = <T extends Anchored>(image: T, shift: GridShift): T | undefined => {
  const from = movePoint(image.from, shift);
  const to = image.to && movePoint(image.to, shift);
  if (!from && (!image.to || !to)) return undefined;
  const nextFrom = from ?? deletionEdge(image.from, shift);
  const nextTo = image.to && (to ?? deletionEdge(image.to, shift));
  return { ...image, from: nextFrom, to: nextTo, range: rangeOf(nextFrom, nextTo) };
};

const shiftChartFormulas = (sheet: WorkbookSheet, shift: GridShift, shiftChart: ChartShift) => {
  const move = (formula: string) => shiftFormula(formula, shift, sheet.name);
  sheet.charts = sheet.charts.map(chart => shiftChart(chart, move));
};

const tableEditError = (name: string, axis: GridAxis) =>
  invalidInput(
    `This edit cuts through ${axis === 'row' ? 'the header or totals row' : 'the columns'} of table ${name}. Remove the table first, or edit around it`
  );

const checkTables = (sheet: WorkbookSheet, shift: GridShift): void => {
  const { axis, index, count } = shift;
  for (const entry of sheet.tables) {
    const { start, end } = parseRange(entry.range);
    const first = start[axis];
    const last = end[axis];
    if (count > 0) {
      if (axis === 'col' && first < index && index <= last) throw tableEditError(entry.name, axis);
      continue;
    }
    const lastRemoved = index - count - 1;
    const touched = first <= lastRemoved && last >= index;
    const whole = first >= index && last <= lastRemoved;
    if (!touched || whole) continue;
    const cutsEdge =
      axis === 'col' ||
      (first >= index && first <= lastRemoved) ||
      (entry.totalsRow !== undefined && last >= index && last <= lastRemoved);
    const bodyRows = last - first + 1 - Math.min(last, lastRemoved) + Math.max(first, index) - 1;
    const minimumRows = entry.totalsRow ? 3 : 2;
    if (cutsEdge || bodyRows < minimumRows) throw tableEditError(entry.name, axis);
  }
};

const moveNote = <T extends { cell: string }>(note: T, shift: GridShift): T | undefined => {
  const { row, col } = coordinateToIndex(note.cell);
  const moved = shiftIndex(shift.axis === 'row' ? row : col, shift);
  if (moved === undefined) return undefined;
  return {
    ...note,
    cell: shift.axis === 'row' ? indexToCoordinate(moved, col) : indexToCoordinate(row, moved),
  };
};

const shiftPivotSources = (sheet: WorkbookSheet, shift: GridShift): void => {
  sheet.pivotTables = sheet.pivotTables.flatMap(entry => {
    const source = splitSheetReference(entry.source);
    if (!source || !isSameSheet(source.sheet, shift.sheet)) return [entry];
    const range = shiftRangeText(source.range, withoutDuplicate(shift));
    return range ? [{ ...entry, source: `${quoteSheetName(source.sheet)}!${range}` }] : [];
  });
};

const moveLines = (sheet: WorkbookSheet, shift: GridShift): void => {
  const target = (index: number) => shiftIndex(index, shift);
  const plain = withoutDuplicate(shift);

  if (shift.axis === 'row') {
    remapInPlace(sheet.data, target);
    if (sheet.rowHeights) sheet.rowHeights = remapRecord(sheet.rowHeights, target);
    sheet.hiddenRows = remapSet(sheet.hiddenRows, target);
    if (sheet.rowOutlineLevels)
      sheet.rowOutlineLevels = remapRecord(sheet.rowOutlineLevels, target);
  } else {
    sheet.data.forEach((row, index) => {
      if (row) sheet.data[index] = remap(row, target);
    });
    if (sheet.columnWidths) sheet.columnWidths = remap(sheet.columnWidths, target);
    sheet.hiddenColumns = remapSet(sheet.hiddenColumns, target);
    if (sheet.columnOutlineLevels) {
      sheet.columnOutlineLevels = remapRecord(sheet.columnOutlineLevels, target);
    }
  }

  const styles: WorkbookSheet['styles'] = {};
  for (const [key, style] of Object.entries(sheet.styles)) {
    const [row, col] = splitStyleKey(key);
    const moved = shift.axis === 'row' ? [target(row), col] : [row, target(col)];
    if (moved[0] !== undefined && moved[1] !== undefined) styles[`${moved[0]}-${moved[1]}`] = style;
  }
  sheet.styles = styles;

  sheet.mergeCells = sheet.mergeCells.flatMap(range => {
    const moved = shiftRangeText(range, plain);
    return moved?.includes(':') ? [moved] : [];
  });

  if (sheet.autoFilter) {
    const range = shiftRangeText(sheet.autoFilter.range, shift);
    if (range) sheet.autoFilter = { range };
    else delete sheet.autoFilter;
  }

  if (sheet.pageSetup) sheet.pageSetup = shiftPrintSetup(sheet.pageSetup, shift);

  sheet.images = sheet.images.flatMap(image => moveImage(image, plain) ?? []);
  sheet.charts = sheet.charts.flatMap(chart => moveImage(chart, plain) ?? []);
  sheet.notes = sheet.notes.flatMap(note => moveNote(note, plain) ?? []);
  sheet.threadedComments = sheet.threadedComments.flatMap(entry => moveNote(entry, plain) ?? []);
  sheet.pivotTables = sheet.pivotTables.flatMap(entry => {
    const moved = moveNote({ cell: entry.target }, plain);
    return moved ? [{ ...entry, target: moved.cell }] : [];
  });
  sheet.tables = sheet.tables.flatMap(entry => {
    const range = shiftRangeText(entry.range, shift);
    return range ? [{ ...entry, range }] : [];
  });
};

export const shiftLines = (
  sheets: WorkbookSheet[],
  sheet: WorkbookSheet,
  names: DefinedNameInput[],
  shift: GridShift,
  shiftChart?: ChartShift
): DefinedNameInput[] => {
  for (const { range } of [...sheet.validations, ...sheet.conditionalFormats])
    normalizeSqref(range);
  sheet.mergeCells.forEach(range => parseRange(range));
  checkTables(sheet, withoutDuplicate(shift));
  if (shift.count > 0) checkRoom(sheet, shift);
  for (const each of sheets) {
    shiftCellFormulas(each, shift);
    shiftRules(each, shift);
    if (shiftChart) shiftChartFormulas(each, shift, shiftChart);
    shiftPivotSources(each, shift);
  }
  moveLines(sheet, shift);
  return names.map(name => ({ ...name, refersTo: shiftFormula(name.refersTo, shift) }));
};

const inRow = (range: string, row: number): boolean => {
  const { start, end } = parseRange(range);
  return start.row === row && end.row === row;
};

export const copyRow = (sheet: WorkbookSheet, source: number, count: number): void => {
  const values = sheet.data[source];
  const prefix = `${source}-`;
  const styleKeys = Object.keys(sheet.styles).filter(key => key.startsWith(prefix));
  const merges = sheet.mergeCells.filter(range => inRow(range, source));
  const links = sheet.hyperlinks.filter(link => inRow(link.range, source));
  const height = sheet.rowHeights?.[source];
  const level = sheet.rowOutlineLevels?.[source];

  for (let offset = 1; offset <= count; offset++) {
    const row = source + offset;
    if (values) {
      sheet.data[row] = values.map(value =>
        isFormulaCell(value) ? { formula: translateFormula(value.formula, offset, 0) } : value
      );
    }
    for (const key of styleKeys) {
      sheet.styles[`${row}-${key.slice(prefix.length)}`] = sheet.styles[key];
    }
    if (height !== undefined) (sheet.rowHeights ??= {})[row] = height;
    if (level) (sheet.rowOutlineLevels ??= {})[row] = level;
    if (sheet.hiddenRows.has(source)) sheet.hiddenRows.add(row);
    for (const range of merges) sheet.mergeCells.push(translateFormula(range, offset, 0));
    for (const link of links) {
      sheet.hyperlinks.push({ ...link, range: translateFormula(link.range, offset, 0) });
    }
  }
};
