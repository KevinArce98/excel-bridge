import { decodeUtf8 } from '../core/bytes';
import { parseRange, quoteSheetName } from '../core/cell-ref';
import {
  isSameSheet,
  lastIndexOf,
  rewriteReferences,
  shiftFormula,
  shiftRangeText,
  shiftSqref,
} from '../core/shift';
import type { GridAxis, GridShift } from '../core/shift';
import { escapeXml } from '../core/xml-escape';
import { decodeText } from '../reader/xml';
import { attributeOf } from '../template/sheet-xml';
import {
  CHART_FORMULA,
  UNIT_FORMULA,
  UNIT_SQREF,
  WORKSHEET_SOURCE,
  rewriteElements,
  setAttribute,
} from '../template/rows';
import { rootChildren } from './carry-xml';
import type { CarriedPackage, CarriedSheet } from './carry';

export interface CarriedSheetRef {
  name: string;
  carried?: CarriedSheet;
}

export const dropModeledPivotTables = (
  sheets: Array<CarriedSheetRef & { pivotTables: Array<{ name: string }> }>
): void => {
  for (const { carried, pivotTables } of sheets) {
    const modeled = new Set(pivotTables.map(entry => entry.name.toLowerCase()));
    for (const pivotTable of carried?.pivotTables ?? []) {
      if (modeled.has(pivotTable.name.toLowerCase())) pivotTable.dropped = true;
    }
  }
};

interface Marker {
  index: number;
  offset: number;
}

const UNIT =
  /<((?:[\w.-]+:)?)(conditionalFormatting|dataValidation|sparkline)(?=[\s/>])([^>]*?)(?:\/>|>([\s\S]*?)<\/\1\2\s*>)/g;
const SPARKLINE_GROUP = /<((?:[\w.-]+:)?)sparklineGroup(?=[\s>])[\s\S]*?<\/\1sparklineGroup\s*>/g;
const HAS_SPARKLINE = /<(?:[\w.-]+:)?sparkline(?=[\s/>])/;
const DATA_VALIDATIONS =
  /(<((?:[\w.-]+:)?)dataValidations(?=[\s>])[^>]*>)([\s\S]*?)(<\/\2dataValidations\s*>)/g;
const DATA_VALIDATION = /<(?:[\w.-]+:)?dataValidation(?=[\s/>])/g;
const ANCHOR =
  /<((?:[\w.-]+:)?)(twoCellAnchor|oneCellAnchor)(?=[\s/>])([^>]*)>([\s\S]*?)<\/\1\2\s*>/g;
const LOCATION = /<(?:[\w.-]+:)?location(?=[\s/>])[^>]*>/;
const WORD = /[\p{L}\p{N}_.\\?$]/u;

export const textOf = (pkg: CarriedPackage, path: string): string | undefined => {
  const content = pkg.parts.get(path);
  return content === undefined || typeof content === 'string' ? content : decodeUtf8(content);
};

export const updatePart = (
  pkg: CarriedPackage,
  path: string,
  transform: (xml: string) => string
): void => {
  const xml = textOf(pkg, path);
  if (xml === undefined) return;
  const next = transform(xml);
  if (next !== xml) pkg.parts.set(path, next);
};

export const chartPaths = (pkg: CarriedPackage): string[] => [
  ...new Set(
    [...pkg.relationships.values()]
      .flat()
      .filter(rel => rel.kind === 'chart' || rel.kind === 'chartEx')
      .map(rel => rel.path)
  ),
];

const closingQuote = (text: string, open: number): number => {
  const quote = text[open];
  let index = open + 1;
  while (index < text.length) {
    if (text[index] !== quote) index++;
    else if (text[index + 1] === quote) index += 2;
    else return index + 1;
  }
  return text.length;
};

export const renameSheetInFormula = (formula: string, from: string, to: string): string => {
  let output = '';
  let index = 0;
  let external = false;
  while (index < formula.length) {
    const character = formula[index];
    const afterBracket = external;
    external = false;
    if (character === '"' || character === "'") {
      const end = closingQuote(formula, index);
      const qualifies = character === "'" && formula[end] === '!';
      const name = formula.slice(index + 1, end - 1).replace(/''/g, "'");
      output +=
        qualifies && !afterBracket && isSameSheet(name, from)
          ? quoteSheetName(to)
          : formula.slice(index, end);
      index = end;
      continue;
    }
    if (character === '[') {
      const end = formula.indexOf(']', index);
      const stop = end < 0 ? formula.length : end + 1;
      output += formula.slice(index, stop);
      index = stop;
      external = true;
      continue;
    }
    if (!WORD.test(character)) {
      output += character;
      index++;
      continue;
    }
    let end = index;
    while (end < formula.length && WORD.test(formula[end])) end++;
    const word = formula.slice(index, end);
    output +=
      formula[end] === '!' && !afterBracket && isSameSheet(word, from) ? quoteSheetName(to) : word;
    index = end;
  }
  return output;
};

export const referencesMissingSheet = (formula: string, sheetNames: string[]): boolean => {
  let missing = false;
  rewriteReferences(formula, reference => {
    if (
      typeof reference.sheet === 'string' &&
      !sheetNames.some(name => isSameSheet(name, reference.sheet as string))
    ) {
      missing = true;
    }
    return undefined;
  });
  return missing;
};

const formulasOf = (xml: string, pattern: RegExp): string[] =>
  [...xml.matchAll(pattern)].map(match => decodeText(match[4]));

export const chartLosesSheet = (xml: string, sheetNames: string[]): boolean =>
  formulasOf(xml, CHART_FORMULA).some(formula => referencesMissingSheet(formula, sheetNames));

const firstRowOf = (sqref: string): number | undefined => {
  try {
    return parseRange(sqref.trim().split(/\s+/)[0]).start.row;
  } catch {
    return undefined;
  }
};

const withoutDuplicate = (shift: GridShift): GridShift => ({ ...shift, duplicate: false });

const shiftUnit = (
  element: string,
  name: string,
  shift: GridShift,
  host: string,
  moves: boolean
): string | undefined => {
  const openEnd = element.indexOf('>') + 1;
  let open = element.slice(0, openEnd);
  let body = element.slice(openEnd);
  const attribute = attributeOf(open, 'sqref');
  const child = UNIT_SQREF.exec(body);
  const raw = attribute ?? child?.[3];
  const sqref = raw === undefined ? undefined : decodeText(raw);
  const duplicated = moves && shift.duplicate && sqref !== undefined;
  const rule =
    duplicated && firstRowOf(sqref as string) === shift.index - 1 ? withoutDuplicate(shift) : shift;
  body = rewriteElements(body, UNIT_FORMULA, formula => shiftFormula(formula, rule, host));
  if (!moves || sqref === undefined) return open + body;
  let shifted: string | undefined;
  try {
    shifted = shiftSqref(sqref, shift, name !== 'sparkline');
  } catch {
    return open + body;
  }
  if (shifted === undefined) return undefined;
  if (shifted === sqref) return open + body;
  if (attribute !== undefined) open = setAttribute(open, 'sqref', shifted);
  else {
    body = body.replace(
      UNIT_SQREF,
      (_, start: string, _prefix, _text, end: string) => start + escapeXml(shifted) + end
    );
  }
  return open + body;
};

const pruneContainers = (ext: string): string =>
  ext
    .replace(SPARKLINE_GROUP, group => (HAS_SPARKLINE.test(group) ? group : ''))
    .replace(DATA_VALIDATIONS, (block, open: string, _prefix, inner: string, close: string) => {
      const count = String(inner.match(DATA_VALIDATION)?.length ?? 0);
      return attributeOf(open, 'count') === undefined
        ? block
        : setAttribute(open, 'count', count) + inner + close;
    });

export const rewriteUnits = (
  ext: string,
  rewrite: (element: string, name: string) => string | undefined
): string | undefined => {
  let units = 0;
  let kept = 0;
  const next = ext.replace(UNIT, (element, _prefix, name: string) => {
    units++;
    const result = rewrite(element, name);
    if (result !== undefined) kept++;
    return result ?? '';
  });
  if (units > 0 && kept === 0) return undefined;
  return kept < units ? pruneContainers(next) : next;
};

const markerPattern = (name: string) =>
  new RegExp(`<((?:[\\w.-]+:)?)${name}>([\\s\\S]*?)<\\/\\1${name}>`);

const fieldPattern = (field: string) =>
  new RegExp(`(<((?:[\\w.-]+:)?)${field}>\\s*)(-?\\d+)(\\s*<\\/\\2${field}>)`);

const readMarker = (anchor: string, name: string, axis: GridAxis): Marker | undefined => {
  const marker = markerPattern(name).exec(anchor);
  const index = marker && fieldPattern(axis).exec(marker[2]);
  if (!marker || !index) return undefined;
  const offset = fieldPattern(`${axis}Off`).exec(marker[2]);
  return { index: Number(index[3]), offset: offset ? Number(offset[3]) : 0 };
};

const writeMarker = (anchor: string, name: string, axis: GridAxis, value: Marker): string =>
  anchor.replace(markerPattern(name), marker =>
    marker
      .replace(
        fieldPattern(axis),
        (_, start: string, _prefix, _value, end: string) => `${start}${value.index}${end}`
      )
      .replace(
        fieldPattern(`${axis}Off`),
        (_, start: string, _prefix, _value, end: string) => `${start}${value.offset}${end}`
      )
  );

const moveAnchor = (
  anchor: string,
  kind: string,
  attributes: string,
  shift: GridShift
): string | undefined => {
  const editAs = attributeOf(attributes, 'editAs') ?? 'twoCell';
  if (kind === 'twoCellAnchor' && editAs === 'absolute') return anchor;
  const { axis, index, count } = shift;
  const from = readMarker(anchor, 'from', axis);
  if (!from) return anchor;
  const to = kind === 'twoCellAnchor' ? readMarker(anchor, 'to', axis) : undefined;
  const last = lastIndexOf(axis);

  if (count > 0) {
    const fromMoves = from.index >= index;
    if (fromMoves && from.index + count > last) return undefined;
    const toMoves =
      to !== undefined &&
      (fromMoves ||
        (editAs !== 'oneCell' && (to.index > index || (to.index === index && to.offset > 0))));
    let result = fromMoves
      ? writeMarker(anchor, 'from', axis, { ...from, index: from.index + count })
      : anchor;
    if (to && toMoves) {
      result = writeMarker(result, 'to', axis, {
        ...to,
        index: Math.min(to.index + count, last + 1),
      });
    }
    return result;
  }

  const lastRemoved = index - count - 1;
  const lastCovered = to ? (to.offset > 0 ? to.index : to.index - 1) : from.index;
  if (from.index >= index && Math.max(lastCovered, from.index) <= lastRemoved) return undefined;
  const move = (marker: Marker): Marker =>
    marker.index < index
      ? marker
      : marker.index > lastRemoved
        ? { ...marker, index: marker.index + count }
        : { index, offset: 0 };
  const nextFrom = move(from);
  const keepsSize = editAs === 'oneCell';
  let result = writeMarker(anchor, 'from', axis, nextFrom);
  if (to) {
    const nextTo = keepsSize ? { ...to, index: to.index + nextFrom.index - from.index } : move(to);
    result = writeMarker(result, 'to', axis, nextTo);
  }
  return result;
};

const shiftDrawing = (xml: string, shift: GridShift, path: string): string => {
  let removed = false;
  const kept = rootChildren(xml, path).map(element => {
    const source = xml.slice(element.start, element.end);
    let lost = false;
    const next = source.replace(ANCHOR, (anchor, _prefix, kind: string, attributes: string) => {
      const moved = moveAnchor(anchor, kind, attributes, shift);
      if (moved === undefined) lost = true;
      return moved ?? anchor;
    });
    if (lost) removed = true;
    return { element, text: lost ? '' : next };
  });
  if (!removed && kept.every(({ element, text }) => text === xml.slice(element.start, element.end)))
    return xml;
  let output = '';
  let cursor = 0;
  for (const { element, text } of kept) {
    output += xml.slice(cursor, element.start) + text;
    cursor = element.end;
  }
  return output + xml.slice(cursor);
};

export const removeDrawingElements = (
  xml: string,
  path: string,
  lost: (element: string) => boolean
): string => {
  let output = '';
  let cursor = 0;
  for (const element of rootChildren(xml, path)) {
    const text = xml.slice(element.start, element.end);
    if (!lost(text)) continue;
    output += xml.slice(cursor, element.start);
    cursor = element.end;
  }
  return cursor === 0 ? xml : output + xml.slice(cursor);
};

const shiftLocation = (xml: string, shift: GridShift): string | undefined => {
  const tag = LOCATION.exec(xml)?.[0];
  const raw = tag && attributeOf(tag, 'ref');
  if (!tag || raw === undefined) return xml;
  let range;
  try {
    range = parseRange(decodeText(raw));
  } catch {
    return xml;
  }
  const { axis, index, count } = shift;
  const first = range.start[axis];
  const last = range.end[axis];
  const lastRemoved = index - count - 1;
  const cut = count > 0 ? first < index && index <= last : first <= lastRemoved && last >= index;
  if (cut) return undefined;
  const moved = shiftRangeText(decodeText(raw), shift);
  if (moved === undefined) return undefined;
  return xml.replace(LOCATION, setAttribute(tag, 'ref', moved));
};

export const shiftCarried = (
  pkg: CarriedPackage,
  sheets: CarriedSheetRef[],
  edited: CarriedSheetRef,
  shift: GridShift
): void => {
  const plain = withoutDuplicate(shift);
  for (const path of chartPaths(pkg)) {
    updatePart(pkg, path, xml =>
      rewriteElements(xml, CHART_FORMULA, formula => shiftFormula(formula, shift))
    );
  }
  for (const cache of pkg.pivotCaches) {
    updatePart(pkg, cache.rel.path, xml =>
      xml.replace(WORKSHEET_SOURCE, tag => {
        const sheet = attributeOf(tag, 'sheet');
        const ref = attributeOf(tag, 'ref');
        if (sheet === undefined || ref === undefined) return tag;
        if (!isSameSheet(decodeText(sheet), edited.name)) return tag;
        let moved: string | undefined;
        try {
          moved = shiftRangeText(decodeText(ref), shift);
        } catch {
          return tag;
        }
        if (moved === undefined) cache.dropped = true;
        return moved === undefined ? tag : setAttribute(tag, 'ref', moved);
      })
    );
  }
  for (const sheet of sheets) {
    const carried = sheet.carried;
    if (!carried) continue;
    const moves = sheet === edited;
    carried.exts = carried.exts.flatMap(
      ext =>
        rewriteUnits(ext, (element, name) => shiftUnit(element, name, shift, sheet.name, moves)) ??
        []
    );
  }
  const carried = edited.carried;
  if (!carried) return;
  if (carried.drawing) {
    const path = carried.drawing.path;
    updatePart(pkg, path, xml => shiftDrawing(xml, plain, path));
  }
  for (const pivotTable of carried.pivotTables) {
    if (pivotTable.dropped) continue;
    const xml = textOf(pkg, pivotTable.rel.path) ?? '';
    const next = shiftLocation(xml, plain);
    if (next === undefined) pivotTable.dropped = true;
    else if (next !== xml) pkg.parts.set(pivotTable.rel.path, next);
  }
};

export const renameCarried = (
  pkg: CarriedPackage,
  sheets: CarriedSheetRef[],
  from: string,
  to: string
): void => {
  const rename = (formula: string) => renameSheetInFormula(formula, from, to);
  for (const path of chartPaths(pkg)) {
    updatePart(pkg, path, xml => rewriteElements(xml, CHART_FORMULA, rename));
  }
  for (const cache of pkg.pivotCaches) {
    updatePart(pkg, cache.rel.path, xml =>
      xml.replace(WORKSHEET_SOURCE, tag => {
        const sheet = attributeOf(tag, 'sheet');
        return sheet !== undefined && isSameSheet(decodeText(sheet), from)
          ? setAttribute(tag, 'sheet', to)
          : tag;
      })
    );
  }
  for (const { carried } of sheets) {
    if (carried) carried.exts = carried.exts.map(ext => rewriteElements(ext, UNIT_FORMULA, rename));
  }
};

export const unitsWithoutMissingSheets = (ext: string, sheetNames: string[]): string | undefined =>
  rewriteUnits(ext, element =>
    formulasOf(element, UNIT_FORMULA).some(formula => referencesMissingSheet(formula, sheetNames))
      ? undefined
      : element
  );
