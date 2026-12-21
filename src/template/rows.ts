import { ExcelBridgeError, invalidInput } from '../core/errors';
import { formatRange, indexToCoordinate, parseRange } from '../core/cell-ref';
import {
  isSameSheet,
  lastIndexOf,
  shiftFormula,
  shiftIndex,
  shiftRangeText,
  shiftSqref,
  translateFormula,
} from '../core/shift';
import type { GridShift } from '../core/shift';
import { escapeXml, escapeXmlAttr } from '../core/xml-escape';
import { resolvePartPath } from '../core/package-paths';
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
const UNIT_FORMULA =
  /<((?:[\w.-]+:)?)(formula|formula1|formula2|f)((?:\s[^>]*)?)>([^<]*)<\/\1\2\s*>/g;
const UNIT_SQREF = /(<((?:[\w.-]+:)?)sqref(?:\s[^>]*)?>)([^<]*)(<\/\2sqref\s*>)/;
const HYPERLINK = /<(?:[\w.-]+:)?hyperlink(?=[\s/>])[^>]*>/g;
const MERGES = /<((?:[\w.-]+:)?)mergeCells(?=[\s/>])[^>]*>[\s\S]*?<\/\1mergeCells\s*>/g;
const MERGE_CELL = /<(?:[\w.-]+:)?mergeCell(?=[\s/>])[^>]*>/g;
const FILTERS = /<(?:[\w.-]+:)?(?:autoFilter|sortState|sortCondition)(?=[\s/>])[^>]*>/g;
const SQREF_RANGES = /<(?:[\w.-]+:)?(?:ignoredError|protectedRange)(?=[\s/>])[^>]*>/g;
const ROW_BREAKS = /<((?:[\w.-]+:)?)rowBreaks(?=[\s/>])[^>]*>[\s\S]*?<\/\1rowBreaks\s*>/g;
const BREAK = /<(?:[\w.-]+:)?brk(?=[\s/>])[^>]*>/g;
const DIMENSION = /<(?:[\w.-]+:)?dimension(?=[\s/>])[^>]*>/;
const DEFINED_NAME = /<((?:[\w.-]+:)?)(definedName)((?:\s[^>]*)?)>([^<]*)<\/\1\2\s*>/g;
const TABLE_RANGES = /<(?:[\w.-]+:)?(?:table|autoFilter|sortState|sortCondition)(?=[\s/>])[^>]*>/g;
const TABLE_FORMULAS =
  /<((?:[\w.-]+:)?)(calculatedColumnFormula|totalsRowFormula)((?:\s[^>]*)?)>([^<]*)<\/\1\2\s*>/g;
const ANCHOR =
  /<((?:[\w.-]+:)?)(twoCellAnchor|oneCellAnchor)(?=[\s/>])([^>]*)>([\s\S]*?)<\/\1\2\s*>/g;
const MARKER_ROW = /(<((?:[\w.-]+:)?)row>\s*)(\d+)(\s*<\/\2row>)/;
const MARKER_ROW_OFFSET = /<(?:[\w.-]+:)?rowOff>\s*(-?\d+)\s*</;
const CLIENT_DATA = /<((?:[\w.-]+:)?)ClientData(?=[\s/>])[^>]*>[\s\S]*?<\/\1ClientData\s*>/g;
const VML_ROW = /(<((?:[\w.-]+:)?)Row>\s*)(\d+)(\s*<\/\2Row>)/;
const VML_ANCHOR = /(<((?:[\w.-]+:)?)Anchor>)([^<]*)(<\/\2Anchor>)/;
const COMMENTS = /<(?:[\w.-]+:)?(?:comment|threadedComment)(?=[\s/>])[^>]*>/g;
const CHART_FORMULA = /<((?:[\w.-]+:)?)(f)((?:\s[^>]*)?)>([^<]*)<\/\1\2\s*>/g;
const WORKSHEET_SOURCE = /<(?:[\w.-]+:)?worksheetSource(?=[\s/>])[^>]*>/g;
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

const setAttribute = (tag: string, name: string, value: string): string => {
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

const rewriteElements = (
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

const shiftCells = (xml: string, sheet: SheetNode, edit: SheetEdit) => {
  const { host, moves } = edit;
  const moved = (row: number) => (moves ? (shiftIndex(row, edit.shift) as number) : row);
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
    }
  }

  const formulas = new Map<CellNode, string>();
  const broken = new Set<string>();
  for (const [cell, formula] of found) {
    const row = rowOf.get(cell) as number;
    const master = formula.si === undefined ? undefined : masters.get(formula.si);
    if (formula.type === 'shared' && master) {
      const cols = cell.col - master.col;
      const own = translateFormula(master.text, row - master.row, cols);
      const expected = shiftFormula(own, ruleAt(edit, row), host);
      const derived = translateFormula(master.shifted, moved(row) - moved(master.row), cols);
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
  for (const row of sheet.rows) {
    const target = moved(row.index);
    const relocated = target !== row.index;
    if (relocated) {
      const open = xml.slice(row.start, row.openEnd);
      splices.push({
        start: row.start,
        end: row.openEnd,
        order: 0,
        text: setAttribute(open, 'r', String(target + 1)),
      });
    }
    for (const cell of row.cells) {
      const formula = found.get(cell);
      const inner = formula
        ? cell.inner.replace(formula.element, () => updatedFormula(cell, formula))
        : cell.inner;
      const renamed = relocated && cell.explicitRef;
      if (inner === cell.inner && !renamed) continue;
      const { open, close } = cellParts(xml, cell, edit.path);
      splices.push({
        start: cell.start,
        end: cell.end,
        order: 0,
        text:
          (renamed ? setAttribute(open, 'r', indexToCoordinate(target, cell.col)) : open) +
          inner +
          close,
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
      throw new ExcelBridgeError(
        'UNSUPPORTED',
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

const rewriteUnit = (element: string, name: string, edit: SheetEdit): string => {
  const openEnd = element.indexOf('>') + 1;
  let open = element.slice(0, openEnd);
  let body = element.slice(openEnd);
  const attribute = attributeOf(open, 'sqref');
  const child = UNIT_SQREF.exec(body);
  const raw = attribute ?? child?.[3];
  const sqref = raw === undefined ? undefined : decodeText(raw);
  const rule = ruleAt(edit, sqref === undefined ? undefined : firstRowOf(sqref));
  body = rewriteElements(body, UNIT_FORMULA, formula => shiftFormula(formula, rule, edit.host));
  if (!edit.moves || sqref === undefined) return open + body;
  const shifted = attempt(() => shiftSqref(sqref, edit.shift, name !== 'sparkline'));
  if (shifted === undefined || shifted === sqref) return open + body;
  if (attribute !== undefined) open = setAttribute(open, 'sqref', shifted);
  else
    body = body.replace(
      UNIT_SQREF,
      (_, start: string, _prefix, _text, end: string) => start + escapeXml(shifted) + end
    );
  return open + body;
};

const rewriteMerges = (block: string, edit: SheetEdit): string => {
  const source = edit.shift.index - 1;
  const copies: string[] = [];
  const shifted = block.replace(MERGE_CELL, tag => {
    const ref = attributeOf(tag, 'ref');
    const range = ref === undefined ? undefined : attempt(() => parseRange(decodeText(ref)));
    if (range && range.start.row === source && range.end.row === source) {
      for (let offset = 1; offset <= edit.shift.count; offset++) {
        copies.push(setAttribute(tag, 'ref', translateFormula(formatRange(range), offset, 0)));
      }
    }
    return rewriteAttribute(tag, 'ref', value => shiftRangeText(value, edit.plain));
  });
  if (!copies.length) return shifted;
  const close = shifted.lastIndexOf('</');
  const grown = shifted.slice(0, close) + copies.join('') + shifted.slice(close);
  const total = String(grown.match(MERGE_CELL)?.length);
  return rewriteAttribute(grown, 'count', () => total);
};

const rewriteTail = (tail: string, edit: SheetEdit): string => {
  const { shift, plain, host, moves } = edit;
  let result = tail.replace(UNIT, (element, _prefix, name: string) =>
    rewriteUnit(element, name, edit)
  );
  result = result.replace(HYPERLINK, tag => {
    const resized = moves ? rewriteAttribute(tag, 'ref', ref => shiftRangeText(ref, plain)) : tag;
    return rewriteAttribute(resized, 'location', location => shiftFormula(location, plain, host));
  });
  if (!moves) return result;
  return result
    .replace(MERGES, block => rewriteMerges(block, edit))
    .replace(FILTERS, tag => rewriteAttribute(tag, 'ref', ref => shiftRangeText(ref, shift)))
    .replace(SQREF_RANGES, tag => rewriteAttribute(tag, 'sqref', sqref => shiftSqref(sqref, shift)))
    .replace(ROW_BREAKS, block =>
      block.replace(BREAK, tag =>
        rewriteAttribute(tag, 'id', id =>
          WHOLE_NUMBER.test(id) ? String(shiftIndex(Number(id), plain) ?? id) : undefined
        )
      )
    );
};

const rewriteWorksheet = (xml: string, sheet: SheetNode, edit: SheetEdit): string => {
  const { splices, formulas, found } = shiftCells(xml, sheet, edit);
  const source = edit.moves
    ? sheet.rows.find(row => row.index === edit.shift.index - 1)
    : undefined;
  if (source) {
    splices.push({
      start: source.end,
      end: source.end,
      order: -1,
      text: copyRows(xml, sheet, source, edit, found, formulas),
    });
  }
  const head = xml.slice(0, sheet.dataStart);
  const shiftedHead = edit.moves
    ? head.replace(DIMENSION, tag =>
        rewriteAttribute(tag, 'ref', ref => shiftRangeText(ref, edit.shift))
      )
    : head;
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
  const xml = pkg.text(partPath.replace(/[^/]+$/, name => `_rels/${name}.rels`));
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

const moveMarker = (anchor: string, name: string, count: number): string =>
  anchor.replace(new RegExp(`<((?:[\\w.-]+:)?)${name}>[\\s\\S]*?<\\/\\1${name}>`), marker =>
    marker.replace(
      MARKER_ROW,
      (_, start: string, _prefix, row: string, end: string) =>
        `${start}${Number(row) + count}${end}`
    )
  );

const markerOf = (anchor: string, name: string) => {
  const marker = new RegExp(`<((?:[\\w.-]+:)?)${name}>([\\s\\S]*?)<\\/\\1${name}>`).exec(anchor);
  const row = marker && MARKER_ROW.exec(marker[2]);
  return row
    ? { row: Number(row[3]), offset: Number(MARKER_ROW_OFFSET.exec(marker[2])?.[1] ?? 0) }
    : undefined;
};

const rewriteDrawing = (xml: string, shift: GridShift): string =>
  xml.replace(ANCHOR, (anchor, _prefix, kind: string, attributes: string) => {
    const editAs = attributeOf(attributes, 'editAs') ?? 'twoCell';
    const from = markerOf(anchor, 'from');
    if (!from || (kind === 'twoCellAnchor' && editAs === 'absolute')) return anchor;
    const fromMoves = from.row >= shift.index;
    let result = fromMoves ? moveMarker(anchor, 'from', shift.count) : anchor;
    const to = kind === 'twoCellAnchor' ? markerOf(anchor, 'to') : undefined;
    const toMoves =
      to !== undefined &&
      (fromMoves ||
        (editAs !== 'oneCell' &&
          (to.row > shift.index || (to.row === shift.index && to.offset > 0))));
    if (toMoves) result = moveMarker(result, 'to', shift.count);
    return result;
  });

const rewriteVml = (xml: string, shift: GridShift): string =>
  xml.replace(CLIENT_DATA, data => {
    const row = VML_ROW.exec(data);
    if (!row || Number(row[3]) < shift.index) return data;
    return data
      .replace(
        VML_ROW,
        (_, start: string, _prefix, value: string, end: string) =>
          `${start}${Number(value) + shift.count}${end}`
      )
      .replace(
        VML_ANCHOR,
        (_, start: string, _prefix, values: string, end: string) =>
          start +
          values
            .split(',')
            .map((value, position) =>
              position === 2 || position === 6
                ? value.replace(/\d+/, number => String(Number(number) + shift.count))
                : value
            )
            .join(',') +
          end
      );
  });

const escapeRegExp = (text: string): string => text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

const mentions = (xml: string, name: string): boolean =>
  /['"&<>]/.test(name) || new RegExp(escapeRegExp(name), 'i').test(xml);

const checkRoom = (sheet: SheetNode, shift: GridShift, row: number): void => {
  const last = lastIndexOf('row');
  if (
    sheet.rows.some(
      candidate => candidate.index >= shift.index && candidate.index + shift.count > last
    )
  ) {
    throw invalidInput(
      `Copying row ${row + 1} of "${shift.sheet}" would push cells past row ${last + 1}, the last one`
    );
  }
};

export const duplicateSheetRow = (
  pkg: TemplatePackage,
  part: SheetPart,
  row: number,
  count: number
): void => {
  const shift: GridShift = {
    sheet: part.name,
    axis: 'row',
    index: row + 1,
    count,
    duplicate: true,
  };
  const plain: GridShift = { ...shift, duplicate: false };
  const editOf = (sheetPart: SheetPart): SheetEdit => ({
    shift,
    plain,
    host: sheetPart.name,
    path: sheetPart.path,
    moves: sheetPart === part,
  });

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
    if (moves) checkRoom(sheet, shift, row);
    const next = rewriteWorksheet(xml, sheet, editOf(sheetPart));
    if (next !== xml) pkg.replace(sheetPart.path, next);
  }

  rewritePart(pkg, 'xl/workbook.xml', xml =>
    rewriteElements(xml, DEFINED_NAME, formula => shiftFormula(formula, shift))
  );

  const edit = editOf(part);
  for (const { type, path } of relationshipsOf(pkg, part.path)) {
    if (type === 'table') {
      rewritePart(pkg, path, xml =>
        rewriteElements(
          xml.replace(TABLE_RANGES, tag =>
            rewriteAttribute(tag, 'ref', ref => shiftRangeText(ref, shift))
          ),
          TABLE_FORMULAS,
          formula => shiftFormula(formula, plain, edit.host)
        )
      );
    } else if (type === 'drawing') {
      rewritePart(pkg, path, xml => rewriteDrawing(xml, shift));
    } else if (type === 'vmlDrawing') {
      rewritePart(pkg, path, xml => rewriteVml(xml, shift));
    } else if (type === 'comments' || type === 'threadedComment') {
      rewritePart(pkg, path, xml =>
        xml.replace(COMMENTS, tag =>
          rewriteAttribute(tag, 'ref', ref => shiftRangeText(ref, plain, false))
        )
      );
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
