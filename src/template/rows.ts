import { ExcelBridgeError, invalidInput } from '../core/errors';
import { formatRange, indexToColumnLetter, indexToCoordinate, parseRange } from '../core/cell-ref';
import type { CellRange } from '../core/cell-ref';
import {
  isSameSheet,
  lastIndexOf,
  shiftFormula,
  shiftIndex,
  shiftRange,
  shiftRangeText,
  shiftSpan,
  shiftSqref,
  translateFormula,
} from '../core/shift';
import type { GridShift } from '../core/shift';
import { escapeXml, escapeXmlAttr } from '../core/xml-escape';
import { relationshipsPathFor, resolvePartPath } from '../core/package-paths';
import { decodeText } from '../reader/xml';
import { RELATIONSHIP } from './package';
import type { SheetPart, TemplatePackage } from './package';
import { applySplices, attributeOf, readTag, scanSheet } from './sheet-xml';
import type { CellNode, RowNode, SheetNode, Splice, XmlTag } from './sheet-xml';

interface SheetEdit {
  shift: GridShift;
  plain: GridShift;
  host: string;
  path: string;
  moves: boolean;
  copyStyle: boolean;
}

interface FormulaElement {
  element: string;
  prefix: string;
  tag: string;
  text?: string;
  type?: string;
  ref?: string;
  si?: string;
}

interface SharedMaster {
  row: number;
  col: number;
  text: string;
  shifted: string;
}

const FORMULA_ELEMENT = /<((?:[\w.-]+:)?)f(?=[\s/>])([^>]*?)(?:\/>|>([^<]*)<\/\1f\s*>)/;
const UNIT =
  /<((?:[\w.-]+:)?)(conditionalFormatting|dataValidation|sparkline)(?=[\s/>])([^>]*?)(?:\/>|>([\s\S]*?)<\/\1\2\s*>)/g;
export const UNIT_FORMULA =
  /<((?:[\w.-]+:)?)(formula|formula1|formula2|f)((?:\s[^>]*)?)>([^<]*)<\/\1\2\s*>/g;
export const UNIT_SQREF = /(<((?:[\w.-]+:)?)sqref(?:\s[^>]*)?>)([^<]*)(<\/\2sqref\s*>)/;
const HYPERLINK = /<(?:[\w.-]+:)?hyperlink(?=[\s/>])[^>]*>/g;
const MERGES = /<((?:[\w.-]+:)?)mergeCells(?=[\s/>])[^>]*>[\s\S]*?<\/\1mergeCells\s*>/g;
const MERGE_CELL = /<(?:[\w.-]+:)?mergeCell(?=[\s/>])[^>]*>/g;
const FILTERS = /<(?:[\w.-]+:)?(?:autoFilter|sortState|sortCondition)(?=[\s/>])[^>]*>/g;
const SQREF_RANGES = /<(?:[\w.-]+:)?(?:ignoredError|protectedRange)(?=[\s/>])[^>]*>/g;
const BREAKS = {
  row: /<((?:[\w.-]+:)?)rowBreaks(?=[\s/>])[^>]*>[\s\S]*?<\/\1rowBreaks\s*>/g,
  col: /<((?:[\w.-]+:)?)colBreaks(?=[\s/>])[^>]*>[\s\S]*?<\/\1colBreaks\s*>/g,
};
const BREAK = /<(?:[\w.-]+:)?brk(?=[\s/>])[^>]*>/g;
const COLS = /<((?:[\w.-]+:)?)cols(?=[\s>])[^>]*>[\s\S]*?<\/\1cols\s*>/;
const COL = /<((?:[\w.-]+:)?)col(?=[\s/>])[^>]*?(?:\/>|>[\s\S]*?<\/\1col\s*>)/g;
const AUTO_FILTER =
  /<((?:[\w.-]+:)?)autoFilter(?=[\s/>])[^>]*?(?:\/>|>[\s\S]*?<\/\1autoFilter\s*>)/g;
const FILTER_COLUMN =
  /<((?:[\w.-]+:)?)filterColumn(?=[\s/>])[^>]*?(?:\/>|>[\s\S]*?<\/\1filterColumn\s*>)/g;
const SORT_STATE = /<((?:[\w.-]+:)?)sortState(?=[\s/>])[^>]*?(?:\/>|>[\s\S]*?<\/\1sortState\s*>)/g;
const TABLE_TAG = /<(?:[\w.-]+:)?table(?=[\s/>])[^>]*>/;
const TABLE_FILTER = /<(?:[\w.-]+:)?autoFilter(?=[\s/>])[^>]*>/;
const SHAPE = /<((?:[\w.-]+:)?)shape(?=[\s>])[^>]*>[\s\S]*?<\/\1shape\s*>/g;
const VML_COLUMN = /(<((?:[\w.-]+:)?)Column>\s*)(\d+)(\s*<\/\2Column>)/;
const COMMENT_ELEMENT =
  /<((?:[\w.-]+:)?)(comment|threadedComment)(?=[\s/>])[^>]*?(?:\/>|>[\s\S]*?<\/\1\2\s*>)/g;
const SPARKLINE_GROUP_WITHOUT_LINES =
  /<((?:[\w.-]+:)?)sparklineGroup(?=[\s>])[^>]*>(?:(?!<(?:[\w.-]+:)?sparkline[\s/>])[\s\S])*?<\/\1sparklineGroup\s*>/g;
const EMPTY_WRAPPERS = [
  'sortState',
  'hyperlinks',
  'protectedRanges',
  'ignoredErrors',
  'dataValidations',
  'conditionalFormattings',
  'sparklineGroups',
  'ext',
  'extLst',
];
const VALIDATION_LISTS =
  /(<((?:[\w.-]+:)?)dataValidations(?=[\s>])[^>]*>)([\s\S]*?)(<\/\2dataValidations\s*>)/g;
const VALIDATION = /<(?:[\w.-]+:)?dataValidation[\s/>]/g;
const REMOVED = Symbol('removed');
const DIMENSION = /<(?:[\w.-]+:)?dimension(?=[\s/>])[^>]*>/;
const DEFINED_NAME = /<((?:[\w.-]+:)?)(definedName)((?:\s[^>]*)?)>([^<]*)<\/\1\2\s*>/g;
const TABLE_RANGES = /<(?:[\w.-]+:)?(?:table|autoFilter|sortState|sortCondition)(?=[\s/>])[^>]*>/g;
const TABLE_FORMULAS =
  /<((?:[\w.-]+:)?)(calculatedColumnFormula|totalsRowFormula)((?:\s[^>]*)?)>([^<]*)<\/\1\2\s*>/g;
const ANCHOR =
  /<((?:[\w.-]+:)?)(twoCellAnchor|oneCellAnchor)(?=[\s/>])([^>]*)>([\s\S]*?)<\/\1\2\s*>/g;
const MARKER = {
  row: /(<((?:[\w.-]+:)?)row>\s*)(\d+)(\s*<\/\2row>)/,
  col: /(<((?:[\w.-]+:)?)col>\s*)(\d+)(\s*<\/\2col>)/,
};
const MARKER_OFFSET = {
  row: /(<((?:[\w.-]+:)?)rowOff>\s*)(-?\d+)(\s*<\/\2rowOff>)/,
  col: /(<((?:[\w.-]+:)?)colOff>\s*)(-?\d+)(\s*<\/\2colOff>)/,
};
const CLIENT_DATA = /<((?:[\w.-]+:)?)ClientData(?=[\s/>])[^>]*>[\s\S]*?<\/\1ClientData\s*>/g;
const VML_ROW = /(<((?:[\w.-]+:)?)Row>\s*)(\d+)(\s*<\/\2Row>)/;
const VML_ANCHOR = /(<((?:[\w.-]+:)?)Anchor>)([^<]*)(<\/\2Anchor>)/;
const COMMENTS = /<(?:[\w.-]+:)?(?:comment|threadedComment)(?=[\s/>])[^>]*>/g;
export const CHART_FORMULA = /<((?:[\w.-]+:)?)(f)((?:\s[^>]*)?)>([^<]*)<\/\1\2\s*>/g;
export const WORKSHEET_SOURCE = /<(?:[\w.-]+:)?worksheetSource(?=[\s/>])[^>]*>/g;
const CHART_PATH = /^xl\/charts\/[^/]+\.xml$/;
const PIVOT_CACHE_PATH = /^xl\/pivotCache\/[^/]+\.xml$/;
const WHOLE_NUMBER = /^\d+$/;

const attempt = <T>(action: () => T): T | undefined => {
  try {
    return action();
  } catch {
    return undefined;
  }
};

const attributePattern = (name: string) => new RegExp(`(\\s${name}\\s*=\\s*)(?:"[^"]*"|'[^']*')`);

export const setAttribute = (tag: string, name: string, value: string): string => {
  const quoted = `"${escapeXmlAttr(value)}"`;
  const pattern = attributePattern(name);
  return pattern.test(tag)
    ? tag.replace(pattern, (_, lead: string) => lead + quoted)
    : tag.replace(/^<[^\s/>]+/, start => `${start} ${name}=${quoted}`);
};

const removeAttributes = (tag: string, ...names: string[]): string =>
  names.reduce((result, name) => result.replace(attributePattern(name), ''), tag);

const rewriteAttribute = (
  tag: string,
  name: string,
  transform: (value: string) => string | undefined
): string => {
  const raw = attributeOf(tag, name);
  if (raw === undefined) return tag;
  const value = decodeText(raw);
  const result = attempt(() => transform(value));
  return result === undefined || result === value ? tag : setAttribute(tag, name, result);
};

const rewriteText = (raw: string, transform: (text: string) => string): string => {
  const text = decodeText(raw);
  const result = transform(text);
  return result === text ? raw : escapeXml(result);
};

export const rewriteElements = (
  xml: string,
  pattern: RegExp,
  transform: (text: string) => string
): string =>
  xml.replace(pattern, (element, ...groups: string[]) => {
    const [prefix, name, attributes, text] = groups;
    const next = rewriteText(text, transform);
    return next === text ? element : `<${prefix}${name}${attributes}>${next}</${prefix}${name}>`;
  });

const parseFormula = (cell: CellNode): FormulaElement | undefined => {
  const match = cell.inner.includes('f') ? FORMULA_ELEMENT.exec(cell.inner) : null;
  if (!match) return undefined;
  const tag = `<${match[1]}f${match[2]}>`;
  return {
    element: match[0],
    prefix: match[1],
    tag,
    text: match[3] === undefined ? undefined : decodeText(match[3]),
    type: attributeOf(tag, 't'),
    ref: attributeOf(tag, 'ref'),
    si: attributeOf(tag, 'si'),
  };
};

const buildFormula = (tag: string, prefix: string, text: string): string =>
  `${tag}${escapeXml(text)}</${prefix}f>`;

const cellParts = (xml: string, cell: CellNode, path: string) => {
  const open = readTag(xml, cell.start, path) as XmlTag;
  return {
    open: xml.slice(cell.start, open.end),
    selfClosing: open.selfClosing,
    close: open.selfClosing ? '' : xml.slice(open.end + cell.inner.length, cell.end),
  };
};

const firstRowOf = (sqref: string): number | undefined =>
  attempt(() => parseRange(sqref.trim().split(/\s+/)[0]).start.row);

const ruleAt = (edit: SheetEdit, row: number | undefined): GridShift =>
  edit.moves && row === edit.shift.index - 1 ? edit.plain : edit.shift;

const isDeletion = (shift: GridShift): boolean => shift.count < 0;

const lastRemovedOf = (shift: GridShift): number => shift.index - shift.count - 1;

const splits = (first: number, last: number, shift: GridShift): boolean => {
  if (!isDeletion(shift)) return first < shift.index && shift.index <= last;
  const lastRemoved = lastRemovedOf(shift);
  const touched = first <= lastRemoved && last >= shift.index;
  return touched && !(first >= shift.index && last <= lastRemoved);
};

const unsupported = (message: string): ExcelBridgeError =>
  new ExcelBridgeError('UNSUPPORTED', message);

const shiftCells = (xml: string, sheet: SheetNode, edit: SheetEdit) => {
  const { host, moves, shift } = edit;
  const byRow = shift.axis === 'row';
  const positionOf = (row: number, col: number): [number, number] | undefined => {
    if (!moves) return [row, col];
    const moved = shiftIndex(byRow ? row : col, shift);
    if (moved === undefined) return undefined;
    return byRow ? [moved, col] : [row, moved];
  };
  const found = new Map<CellNode, FormulaElement>();
  const rowOf = new Map<CellNode, number>();
  const masters = new Map<string, SharedMaster>();

  for (const row of sheet.rows) {
    for (const cell of row.cells) {
      const formula = parseFormula(cell);
      if (!formula) continue;
      found.set(cell, formula);
      rowOf.set(cell, row.index);
      const { type, si, ref, text } = formula;
      if (type === 'shared' && si !== undefined && ref !== undefined && text !== undefined) {
        const shifted = shiftFormula(text, ruleAt(edit, row.index), host);
        masters.set(si, { row: row.index, col: cell.col, text, shifted });
      }
      const spans = (type === 'array' || type === 'dataTable') && ref !== undefined;
      const range = spans && moves && !shift.duplicate ? attempt(() => parseRange(ref)) : undefined;
      if (range && splits(range.start[shift.axis], range.end[shift.axis], shift)) {
        throw unsupported(
          `Cell ${host}!${indexToCoordinate(row.index, cell.col)} holds an array formula or data table over ${formatRange(range)}, which this edit would split`
        );
      }
    }
  }

  const formulas = new Map<CellNode, string>();
  const broken = new Set<string>();
  for (const [cell, formula] of found) {
    const row = rowOf.get(cell) as number;
    const target = positionOf(row, cell.col);
    if (!target) continue;
    const master = formula.si === undefined ? undefined : masters.get(formula.si);
    if (formula.type === 'shared' && master) {
      const own = translateFormula(master.text, row - master.row, cell.col - master.col);
      const expected = shiftFormula(own, ruleAt(edit, row), host);
      const origin = positionOf(master.row, master.col);
      const derived =
        origin && translateFormula(master.shifted, target[0] - origin[0], target[1] - origin[1]);
      if (expected !== derived) broken.add(formula.si as string);
      formulas.set(cell, expected);
    } else if (formula.text !== undefined) {
      formulas.set(cell, shiftFormula(formula.text, ruleAt(edit, row), host));
    }
  }

  const updatedFormula = (cell: CellNode, formula: FormulaElement): string => {
    const { prefix, tag, text, type, si } = formula;
    const shifted = formulas.get(cell);
    if (shifted === undefined) return formula.element;
    if (type === 'shared' && si !== undefined && masters.has(si)) {
      if (broken.has(si))
        return buildFormula(removeAttributes(tag, 't', 'ref', 'si'), prefix, shifted);
      if (text === undefined) return formula.element;
    }
    const resized =
      moves && type !== undefined && type !== 'normal'
        ? rewriteAttribute(tag, 'ref', ref => shiftRangeText(ref, edit.plain))
        : tag;
    return shifted === text && resized === tag
      ? formula.element
      : buildFormula(resized, prefix, shifted);
  };

  const splices: Splice[] = [];
  const remove = (start: number, end: number) => splices.push({ start, end, order: 0, text: '' });
  for (const row of sheet.rows) {
    const target = moves && byRow ? shiftIndex(row.index, shift) : row.index;
    if (target === undefined) {
      remove(row.start, row.end);
      continue;
    }
    const relocated = target !== row.index;
    const open = xml.slice(row.start, row.openEnd);
    const reopened = relocated
      ? setAttribute(open, 'r', String(target + 1))
      : moves && !byRow
        ? removeAttributes(open, 'spans')
        : open;
    if (reopened !== open) {
      splices.push({ start: row.start, end: row.openEnd, order: 0, text: reopened });
    }
    for (const cell of row.cells) {
      const col = moves && !byRow ? shiftIndex(cell.col, shift) : cell.col;
      if (col === undefined) {
        remove(cell.start, cell.end);
        continue;
      }
      const formula = found.get(cell);
      const inner = formula
        ? cell.inner.replace(formula.element, () => updatedFormula(cell, formula))
        : cell.inner;
      const renamed = (relocated && cell.explicitRef) || col !== cell.col;
      if (inner === cell.inner && !renamed) continue;
      const parts = cellParts(xml, cell, edit.path);
      splices.push({
        start: cell.start,
        end: cell.end,
        order: 0,
        text:
          (renamed ? setAttribute(parts.open, 'r', indexToCoordinate(target, col)) : parts.open) +
          inner +
          parts.close,
      });
    }
  }
  return { splices, formulas, found };
};

const isSingleCell = (ref: string | undefined): boolean =>
  attempt(() => {
    const { start, end } = parseRange(ref as string);
    return start.row === end.row && start.col === end.col;
  }) === true;

const copyCell = (
  xml: string,
  cell: CellNode,
  target: number,
  offset: number,
  formula: FormulaElement | undefined,
  text: string | undefined,
  edit: SheetEdit
): string => {
  const { open, selfClosing, close } = cellParts(xml, cell, edit.path);
  const reference = indexToCoordinate(target, cell.col);
  const copyOpen = setAttribute(open, 'r', reference);
  if (selfClosing || !formula || text === undefined) {
    return selfClosing ? copyOpen : copyOpen + cell.inner + close;
  }
  let tag = removeAttributes(formula.tag, 't', 'ref', 'si');
  if (formula.type === 'array' || formula.type === 'dataTable') {
    if (formula.type === 'dataTable' || !isSingleCell(formula.ref)) {
      throw unsupported(
        `Cell ${edit.host}!${indexToCoordinate(target - offset, cell.col)} holds an array formula or data table over several cells, so its row cannot be copied`
      );
    }
    tag = setAttribute(formula.tag, 'ref', reference);
  }
  return (
    removeAttributes(copyOpen, 't') +
    buildFormula(tag, formula.prefix, translateFormula(text, offset, 0)) +
    close
  );
};

const copyRows = (
  xml: string,
  sheet: SheetNode,
  row: RowNode,
  edit: SheetEdit,
  found: Map<CellNode, FormulaElement>,
  formulas: Map<CellNode, string>
): string => {
  let copies = '';
  const open = xml.slice(row.start, row.openEnd);
  for (let offset = 1; offset <= edit.shift.count; offset++) {
    const target = row.index + offset;
    copies += setAttribute(open, 'r', String(target + 1));
    if (row.selfClosing) continue;
    for (const cell of row.cells) {
      copies += copyCell(xml, cell, target, offset, found.get(cell), formulas.get(cell), edit);
    }
    copies += `</${sheet.prefix}row>`;
  }
  return copies;
};

const styledRows = (xml: string, sheet: SheetNode, row: RowNode, count: number): string => {
  const open = removeAttributes(
    xml.slice(row.start, row.openEnd).replace(/\s*\/>$/, '>'),
    'hidden',
    'collapsed'
  );
  let rows = '';
  for (let offset = 1; offset <= count; offset++) {
    const target = row.index + offset;
    rows += setAttribute(open, 'r', String(target + 1));
    for (const cell of row.cells) {
      if (cell.style !== undefined) {
        rows += `<${sheet.prefix}c r="${indexToCoordinate(target, cell.col)}" s="${cell.style}"/>`;
      }
    }
    rows += `</${sheet.prefix}row>`;
  }
  return rows;
};

const unitBase = (sqref: string, shifted: string, shift: GridShift): [number, number] | undefined =>
  attempt(() => {
    const before = parseRange(sqref.trim().split(/\s+/)[0]).start;
    const after = parseRange(shifted.split(' ')[0]).start;
    const axis = shift.axis;
    const original = {
      ...after,
      [axis]: after[axis] < shift.index ? after[axis] : after[axis] - shift.count,
    };
    return [original.row - before.row, original.col - before.col] as [number, number];
  });

const rewriteUnit = (element: string, name: string, edit: SheetEdit): string => {
  const openEnd = element.indexOf('>') + 1;
  let open = element.slice(0, openEnd);
  let body = element.slice(openEnd);
  const attribute = attributeOf(open, 'sqref');
  const child = UNIT_SQREF.exec(body);
  const raw = attribute ?? child?.[3];
  const sqref = raw === undefined ? undefined : decodeText(raw);
  const rule = ruleAt(edit, sqref === undefined ? undefined : firstRowOf(sqref));
  const shifted =
    edit.moves && sqref !== undefined
      ? attempt(() => shiftSqref(sqref, edit.shift, name !== 'sparkline') ?? REMOVED)
      : undefined;
  if (shifted === REMOVED) return isDeletion(edit.shift) ? '' : element;
  const [rows, cols] =
    typeof shifted === 'string' && name !== 'sparkline' && isDeletion(edit.shift)
      ? (unitBase(sqref as string, shifted, edit.shift) ?? [0, 0])
      : [0, 0];
  body = rewriteElements(body, UNIT_FORMULA, formula =>
    shiftFormula(translateFormula(formula, rows, cols), rule, edit.host)
  );
  if (shifted === undefined || shifted === sqref) return open + body;
  if (attribute !== undefined) open = setAttribute(open, 'sqref', shifted);
  else
    body = body.replace(
      UNIT_SQREF,
      (_, start: string, _prefix, _text, end: string) => start + escapeXml(shifted) + end
    );
  return open + body;
};

const isSelfClosing = (tag: string): boolean => /\/\s*>$/.test(tag);

const recount = (block: string, pattern: RegExp, attributes: string[]): string => {
  let result = block;
  for (const name of attributes) {
    const tags = block.match(pattern) ?? [];
    const count =
      name === 'manualBreakCount'
        ? tags.filter(tag => attributeOf(tag, 'man') === '1' || attributeOf(tag, 'man') === 'true')
            .length
        : tags.length;
    result = rewriteAttribute(result, name, () => String(count));
  }
  return result;
};

const rewriteMerges = (block: string, edit: SheetEdit): string => {
  const source = edit.shift.index - 1;
  const copies: string[] = [];
  let removed = false;
  const shifted = block.replace(MERGE_CELL, tag => {
    const ref = attributeOf(tag, 'ref');
    const range = ref === undefined ? undefined : attempt(() => parseRange(decodeText(ref)));
    if (range && edit.shift.duplicate && range.start.row === source && range.end.row === source) {
      for (let offset = 1; offset <= edit.shift.count; offset++) {
        copies.push(setAttribute(tag, 'ref', translateFormula(formatRange(range), offset, 0)));
      }
    }
    const moved = range && shiftRange(range, edit.plain);
    const collapses =
      !moved || (isSingleCell(formatRange(moved)) && !isSingleCell(formatRange(range)));
    if (range && isSelfClosing(tag) && collapses) {
      removed = true;
      return '';
    }
    return rewriteAttribute(tag, 'ref', value => shiftRangeText(value, edit.plain));
  });
  if (!copies.length && !removed) return shifted;
  const close = shifted.lastIndexOf('</');
  const grown = shifted.slice(0, close) + copies.join('') + shifted.slice(close);
  const total = grown.match(MERGE_CELL)?.length ?? 0;
  return total ? rewriteAttribute(grown, 'count', () => String(total)) : '';
};

const rewriteAutoFilter = (element: string, shift: GridShift): string => {
  const range = rangeAttribute(element, 'ref');
  if (!range) return element;
  const moved = shiftRange(range, shift);
  if (!moved) return isDeletion(shift) ? '' : element;
  if (shift.axis !== 'col') return element;
  return element.replace(FILTER_COLUMN, column => {
    const colId = Number(attributeOf(column, 'colId'));
    if (!Number.isInteger(colId)) return column;
    const target = shiftIndex(range.start.col + colId, shift);
    return target === undefined
      ? ''
      : setAttribute(column, 'colId', String(target - moved.start.col));
  });
};

const rangeAttribute = (tag: string, name: string): CellRange | undefined => {
  const value = attributeOf(tag, name);
  return value === undefined ? undefined : attempt(() => parseRange(decodeText(value)));
};

const vanishes = (tag: string, shift: GridShift, grows = true): boolean => {
  const range = rangeAttribute(tag, 'ref');
  return !!range && !shiftRange(range, shift, grows);
};

const rewriteFilters = (tail: string, shift: GridShift): string => {
  let result = tail.replace(AUTO_FILTER, element => rewriteAutoFilter(element, shift));
  if (isDeletion(shift)) {
    result = result.replace(SORT_STATE, element => (vanishes(element, shift) ? '' : element));
  }
  return result.replace(FILTERS, tag =>
    isDeletion(shift) && isSelfClosing(tag) && vanishes(tag, shift)
      ? ''
      : rewriteAttribute(tag, 'ref', ref => shiftRangeText(ref, shift))
  );
};

const rewriteSqrefRanges = (tail: string, shift: GridShift): string =>
  tail.replace(SQREF_RANGES, tag => {
    if (isDeletion(shift) && isSelfClosing(tag)) {
      const sqref = attributeOf(tag, 'sqref');
      const moved =
        sqref === undefined
          ? undefined
          : attempt(() => shiftSqref(decodeText(sqref), shift) ?? REMOVED);
      if (moved === REMOVED) return '';
    }
    return rewriteAttribute(tag, 'sqref', sqref => shiftSqref(sqref, shift));
  });

const rewriteBreaks = (tail: string, edit: SheetEdit): string =>
  tail.replace(BREAKS[edit.shift.axis], block => {
    let removed = false;
    const shifted = block.replace(BREAK, tag => {
      const id = attributeOf(tag, 'id');
      if (id === undefined || !WHOLE_NUMBER.test(id)) return tag;
      const moved = shiftIndex(Number(id), edit.plain);
      if (moved === undefined && isDeletion(edit.shift) && isSelfClosing(tag)) {
        removed = true;
        return '';
      }
      return moved === undefined || moved === Number(id)
        ? tag
        : setAttribute(tag, 'id', String(moved));
    });
    if (!removed) return shifted;
    return (shifted.match(BREAK)?.length ?? 0) === 0
      ? ''
      : recount(shifted, BREAK, ['count', 'manualBreakCount']);
  });

const pruneEmpty = (tail: string): string => {
  let result = tail.replace(SPARKLINE_GROUP_WITHOUT_LINES, '');
  for (const name of EMPTY_WRAPPERS) {
    const empty = new RegExp(
      `<((?:[\\w.-]+:)?)${name}(?=[\\s/>])[^>]*?(?:\\/>|>\\s*<\\/\\1${name}\\s*>)`,
      'g'
    );
    result = result.replace(empty, '');
  }
  return result.replace(
    VALIDATION_LISTS,
    (_, open: string, _prefix, body: string, close: string) =>
      rewriteAttribute(open, 'count', () => String(body.match(VALIDATION)?.length ?? 0)) +
      body +
      close
  );
};

const rewriteTail = (tail: string, edit: SheetEdit): string => {
  const { shift, plain, host, moves } = edit;
  let result = tail.replace(UNIT, (element, _prefix, name: string) =>
    rewriteUnit(element, name, edit)
  );
  result = result.replace(HYPERLINK, tag => {
    if (moves && isDeletion(shift) && isSelfClosing(tag) && vanishes(tag, plain)) return '';
    const resized = moves ? rewriteAttribute(tag, 'ref', ref => shiftRangeText(ref, plain)) : tag;
    return rewriteAttribute(resized, 'location', location => shiftFormula(location, plain, host));
  });
  if (!moves) return result;
  result = rewriteBreaks(
    rewriteSqrefRanges(
      rewriteFilters(
        result.replace(MERGES, block => rewriteMerges(block, edit)),
        shift
      ),
      shift
    ),
    edit
  );
  return isDeletion(shift) ? pruneEmpty(result) : result;
};

const rewriteCols = (head: string, shift: GridShift): string =>
  head.replace(COLS, block => {
    let kept = 0;
    const shifted = block.replace(COL, tag => {
      const min = Number(attributeOf(tag, 'min'));
      const max = Number(attributeOf(tag, 'max'));
      if (!Number.isInteger(min) || !Number.isInteger(max) || min < 1 || max < min) {
        kept++;
        return tag;
      }
      const span = shiftSpan(min - 1, max - 1, shift);
      if (!span) return '';
      kept++;
      return setAttribute(
        setAttribute(tag, 'min', String(span[0] + 1)),
        'max',
        String(span[1] + 1)
      );
    });
    return kept ? shifted : '';
  });

const rewriteWorksheet = (xml: string, sheet: SheetNode, edit: SheetEdit): string => {
  const { splices, formulas, found } = shiftCells(xml, sheet, edit);
  const source = edit.moves
    ? sheet.rows.find(row => row.index === edit.shift.index - 1)
    : undefined;
  if (source && (edit.shift.duplicate || edit.copyStyle)) {
    splices.push({
      start: source.end,
      end: source.end,
      order: -1,
      text: edit.shift.duplicate
        ? copyRows(xml, sheet, source, edit, found, formulas)
        : styledRows(xml, sheet, source, edit.shift.count),
    });
  }
  const head = xml.slice(0, sheet.dataStart);
  let shiftedHead = head;
  if (edit.moves) {
    shiftedHead = head.replace(DIMENSION, tag =>
      rewriteAttribute(tag, 'ref', ref => shiftRangeText(ref, edit.shift))
    );
    if (edit.shift.axis === 'col') shiftedHead = rewriteCols(shiftedHead, edit.shift);
  }
  if (shiftedHead !== head) {
    splices.push({ start: 0, end: sheet.dataStart, order: 0, text: shiftedHead });
  }
  const tail = xml.slice(sheet.dataEnd);
  const shiftedTail = rewriteTail(tail, edit);
  if (shiftedTail !== tail) {
    splices.push({ start: sheet.dataEnd, end: xml.length, order: 0, text: shiftedTail });
  }
  return splices.length ? applySplices(xml, splices) : xml;
};

const rewritePart = (
  pkg: TemplatePackage,
  path: string,
  transform: (xml: string) => string
): void => {
  const xml = pkg.text(path);
  if (xml === undefined) return;
  const next = transform(xml);
  if (next !== xml) pkg.replace(path, next);
};

const relationshipsOf = (pkg: TemplatePackage, partPath: string) => {
  const xml = pkg.text(relationshipsPathFor(partPath));
  const directory = partPath.slice(0, partPath.lastIndexOf('/'));
  return (xml?.match(RELATIONSHIP) ?? []).flatMap(element => {
    const type = attributeOf(element, 'Type');
    const target = attributeOf(element, 'Target');
    if (!type || !target || attributeOf(element, 'TargetMode') === 'External') return [];
    return [
      {
        type: type.slice(type.lastIndexOf('/') + 1),
        path: resolvePartPath(directory, decodeText(target)),
      },
    ];
  });
};

interface MarkerPoint {
  index: number;
  offset: number;
}

const markerOf = (anchor: string, name: string, axis: GridShift['axis']) => {
  const marker = new RegExp(`<((?:[\\w.-]+:)?)${name}>([\\s\\S]*?)<\\/\\1${name}>`).exec(anchor);
  const index = marker && MARKER[axis].exec(marker[2]);
  return index
    ? { index: Number(index[3]), offset: Number(MARKER_OFFSET[axis].exec(marker[2])?.[3] ?? 0) }
    : undefined;
};

const setMarker = (
  anchor: string,
  name: string,
  axis: GridShift['axis'],
  point: MarkerPoint
): string =>
  anchor.replace(new RegExp(`<((?:[\\w.-]+:)?)${name}>[\\s\\S]*?<\\/\\1${name}>`), marker =>
    marker
      .replace(
        MARKER[axis],
        (_, start: string, _prefix, _value, end: string) => `${start}${point.index}${end}`
      )
      .replace(
        MARKER_OFFSET[axis],
        (_, start: string, _prefix, _value, end: string) => `${start}${point.offset}${end}`
      )
  );

const movePoint = (point: MarkerPoint, shift: GridShift): MarkerPoint => {
  const moved = shiftIndex(point.index, shift);
  return moved === undefined ? { index: shift.index, offset: 0 } : { ...point, index: moved };
};

const rewriteDrawing = (xml: string, shift: GridShift): string =>
  xml.replace(ANCHOR, (anchor, _prefix, kind: string, attributes: string) => {
    const { axis, index, count } = shift;
    const editAs = attributeOf(attributes, 'editAs') ?? 'twoCell';
    const from = markerOf(anchor, 'from', axis);
    if (!from || (kind === 'twoCellAnchor' && editAs === 'absolute')) return anchor;
    const to = kind === 'twoCellAnchor' ? markerOf(anchor, 'to', axis) : undefined;
    let nextFrom: MarkerPoint;
    let nextTo: MarkerPoint | undefined;
    if (count > 0) {
      const fromMoves = from.index >= index;
      nextFrom = fromMoves ? { ...from, index: from.index + count } : from;
      const toMoves =
        to !== undefined &&
        (fromMoves ||
          (editAs !== 'oneCell' && (to.index > index || (to.index === index && to.offset > 0))));
      nextTo = to && (toMoves ? { ...to, index: to.index + count } : to);
    } else {
      nextFrom = movePoint(from, shift);
      nextTo =
        to &&
        (editAs === 'oneCell'
          ? { ...to, index: to.index + nextFrom.index - from.index }
          : movePoint(to, shift));
    }
    let result = anchor;
    if (nextFrom.index !== from.index || nextFrom.offset !== from.offset) {
      result = setMarker(result, 'from', axis, nextFrom);
    }
    if (to && nextTo && (nextTo.index !== to.index || nextTo.offset !== to.offset)) {
      result = setMarker(result, 'to', axis, nextTo);
    }
    return result;
  });

const anchorPositions = { row: [2, 6], col: [0, 4] };

const rewriteVml = (xml: string, shift: GridShift): string => {
  const cellOf = shift.axis === 'row' ? VML_ROW : VML_COLUMN;
  const removed = (data: string) => {
    const cell = cellOf.exec(data);
    return !!cell && shiftIndex(Number(cell[3]), shift) === undefined;
  };
  const kept = isDeletion(shift)
    ? xml.replace(SHAPE, shape => {
        const data = shape.match(CLIENT_DATA)?.[0];
        return data && VML_ROW.test(data) && removed(data) ? '' : shape;
      })
    : xml;
  return kept.replace(CLIENT_DATA, data => {
    const cell = cellOf.exec(data);
    if (!cell || !VML_ROW.test(data) || Number(cell[3]) < shift.index || removed(data)) {
      return data;
    }
    const move = (value: number) =>
      isDeletion(shift) ? movePoint({ index: value, offset: 0 }, shift).index : value + shift.count;
    return data
      .replace(
        cellOf,
        (_, start: string, _prefix, value: string, end: string) =>
          `${start}${move(Number(value))}${end}`
      )
      .replace(
        VML_ANCHOR,
        (_, start: string, _prefix, values: string, end: string) =>
          start +
          values
            .split(',')
            .map((value, position) =>
              anchorPositions[shift.axis].includes(position)
                ? value.replace(/\d+/, number => String(move(Number(number))))
                : value
            )
            .join(',') +
          end
      );
  });
};

const rewriteComments = (xml: string, plain: GridShift): string => {
  const kept = isDeletion(plain)
    ? xml.replace(COMMENT_ELEMENT, element =>
        vanishes(element.slice(0, element.indexOf('>') + 1), plain, false) ? '' : element
      )
    : xml;
  return kept.replace(COMMENTS, tag =>
    rewriteAttribute(tag, 'ref', ref => shiftRangeText(ref, plain, false))
  );
};

const escapeRegExp = (text: string): string => text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

const mentions = (xml: string, name: string): boolean =>
  /['"&<>]/.test(name) || new RegExp(escapeRegExp(name), 'i').test(xml);

const lineName = (shift: GridShift, index: number): string =>
  shift.axis === 'row' ? `row ${index + 1}` : `column ${indexToColumnLetter(index)}`;

const checkRoom = (sheet: SheetNode, shift: GridShift, label: string): void => {
  const last = lastIndexOf(shift.axis);
  const pushed = (index: number) => index >= shift.index && index + shift.count > last;
  const overflows =
    shift.axis === 'row'
      ? sheet.rows.some(row => pushed(row.index))
      : sheet.rows.some(row => row.cells.some(cell => pushed(cell.col)));
  if (overflows) {
    throw invalidInput(
      `${label} of "${shift.sheet}" would push cells past ${lineName(shift, last)}, the last one`
    );
  }
};

const tableError = (name: string, message: string): ExcelBridgeError =>
  invalidInput(
    `This edit ${message} table ${name}. Remove the table from the template first, or edit around it`
  );

const checkTable = (xml: string, shift: GridShift): void => {
  const tag = TABLE_TAG.exec(xml)?.[0];
  const range = tag && rangeAttribute(tag, 'ref');
  if (!tag || !range) return;
  const name = decodeText(attributeOf(tag, 'displayName') ?? attributeOf(tag, 'name') ?? '');
  const { axis, index, count } = shift;
  const first = range.start[axis];
  const last = range.end[axis];
  if (count > 0) {
    if (axis === 'col' && first < index && index <= last)
      throw tableError(name, 'cuts through the columns of');
    return;
  }
  const lastRemoved = lastRemovedOf(shift);
  if (first > lastRemoved || last < index) return;
  if (first >= index && last <= lastRemoved) throw tableError(name, 'deletes');
  const totals = Number(attributeOf(tag, 'totalsRowCount') ?? 0) > 0;
  const cutsEdge =
    axis === 'col' ||
    (first >= index && first <= lastRemoved) ||
    (totals && last >= index && last <= lastRemoved);
  const rows = last - first + 1 - (Math.min(last, lastRemoved) - Math.max(first, index) + 1);
  if (cutsEdge || rows < (totals ? 3 : 2)) {
    throw tableError(
      name,
      axis === 'row' ? 'cuts through the header or totals row of' : 'cuts through the columns of'
    );
  }
};

const tableFilterRange = (tableXml: string): string | undefined => {
  const tag = TABLE_TAG.exec(tableXml)?.[0] as string;
  const range = attempt(() => parseRange(decodeText(attributeOf(tag, 'ref') as string)));
  if (!range) return undefined;
  const totals = Number(attributeOf(tag, 'totalsRowCount') ?? 0);
  const end = { ...range.end, row: range.end.row - (totals > 0 ? totals : 0) };
  return formatRange({ start: range.start, end } as CellRange);
};

const rewriteTable = (xml: string, shift: GridShift, plain: GridShift, host: string): string => {
  const shifted = xml.replace(TABLE_RANGES, tag =>
    rewriteAttribute(tag, 'ref', ref => shiftRangeText(ref, shift))
  );
  const filter = shifted !== xml ? tableFilterRange(shifted) : undefined;
  const fitted =
    filter === undefined
      ? shifted
      : shifted.replace(TABLE_FILTER, tag => rewriteAttribute(tag, 'ref', () => filter));
  return rewriteElements(fitted, TABLE_FORMULAS, formula => shiftFormula(formula, plain, host));
};

export const shiftSheetLines = (
  pkg: TemplatePackage,
  part: SheetPart,
  shift: GridShift,
  copyStyle = false
): void => {
  const plain: GridShift = { ...shift, duplicate: false };
  const editOf = (sheetPart: SheetPart): SheetEdit => ({
    shift,
    plain,
    host: sheetPart.name,
    path: sheetPart.path,
    moves: sheetPart === part,
    copyStyle,
  });
  const related = relationshipsOf(pkg, part.path);
  if (!shift.duplicate) {
    for (const { type, path } of related) {
      const xml = type === 'table' ? pkg.text(path) : undefined;
      if (xml !== undefined) checkTable(xml, plain);
    }
  }

  for (const sheetPart of pkg.sheets) {
    const moves = sheetPart === part;
    const xml = pkg.text(sheetPart.path);
    if (xml === undefined) {
      if (moves) {
        throw new ExcelBridgeError('INVALID_FILE', `Sheet "${part.name}" has no part ${part.path}`);
      }
      continue;
    }
    if (!moves && !mentions(xml, part.name)) continue;
    const sheet = scanSheet(xml, sheetPart.path);
    if (!sheet) {
      if (moves) throw invalidInput(`Sheet "${part.name}" is not a worksheet`);
      continue;
    }
    if (moves && shift.count > 0) {
      checkRoom(
        sheet,
        shift,
        shift.duplicate
          ? `Copying row ${shift.index}`
          : `Inserting ${shift.axis === 'row' ? 'rows' : 'columns'} at ${lineName(shift, shift.index)}`
      );
    }
    const next = rewriteWorksheet(xml, sheet, editOf(sheetPart));
    if (next !== xml) pkg.replace(sheetPart.path, next);
  }

  rewritePart(pkg, 'xl/workbook.xml', xml =>
    rewriteElements(xml, DEFINED_NAME, formula => shiftFormula(formula, shift))
  );

  for (const { type, path } of related) {
    if (type === 'table') {
      rewritePart(pkg, path, xml => rewriteTable(xml, shift, plain, part.name));
    } else if (type === 'drawing') {
      rewritePart(pkg, path, xml => rewriteDrawing(xml, shift));
    } else if (type === 'vmlDrawing') {
      rewritePart(pkg, path, xml => rewriteVml(xml, shift));
    } else if (type === 'comments' || type === 'threadedComment') {
      rewritePart(pkg, path, xml => rewriteComments(xml, plain));
    }
  }

  for (const path of pkg.paths()) {
    if (CHART_PATH.test(path)) {
      rewritePart(pkg, path, xml =>
        rewriteElements(xml, CHART_FORMULA, formula => shiftFormula(formula, shift))
      );
    } else if (PIVOT_CACHE_PATH.test(path)) {
      rewritePart(pkg, path, xml =>
        xml.replace(WORKSHEET_SOURCE, tag => {
          const sheet = attributeOf(tag, 'sheet');
          return sheet !== undefined && isSameSheet(decodeText(sheet), part.name)
            ? rewriteAttribute(tag, 'ref', ref => shiftRangeText(ref, shift))
            : tag;
        })
      );
    }
  }
};

export const duplicateSheetRow = (
  pkg: TemplatePackage,
  part: SheetPart,
  row: number,
  count: number
): void =>
  shiftSheetLines(pkg, part, {
    sheet: part.name,
    axis: 'row',
    index: row + 1,
    count,
    duplicate: true,
  });
