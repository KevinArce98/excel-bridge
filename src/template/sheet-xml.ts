import { ExcelBridgeError } from '../core/errors';
import { columnLetterToIndex, formatRange, indexToCoordinate, parseRange } from '../core/cell-ref';
import type { CellRange } from '../core/cell-ref';

export interface XmlTag {
  start: number;
  end: number;
  name: string;
  closing: boolean;
  selfClosing: boolean;
}

export interface CellNode {
  start: number;
  end: number;
  nameEnd: number;
  col: number;
  explicitRef: boolean;
  style?: string;
  type?: string;
  inner: string;
}

export interface RowNode {
  start: number;
  openEnd: number;
  end: number;
  index: number;
  explicitRef: boolean;
  selfClosing: boolean;
  cells: CellNode[];
}

export interface SheetNode {
  prefix: string;
  dataStart: number;
  dataEnd: number;
  dataCloseStart: number;
  dataSelfClosing: boolean;
  rows: RowNode[];
  dimension?: { start: number; end: number; ref: string };
}

export interface CellWrite<T> {
  row: number;
  col: number;
  value: T;
  style?: string;
}

export interface RenderedCell<T> extends CellWrite<T> {
  existing?: CellNode;
}

export interface Splice {
  start: number;
  end: number;
  order: number;
  text: string;
}

const MAX_COLUMNS = 16384;
const CELL_REFERENCE = /^\$?([A-Za-z]{1,3})\$?(\d+)$/;

const malformed = (path: string, message: string): ExcelBridgeError =>
  new ExcelBridgeError('INVALID_FILE', `${path}: ${message}`);

export const attributeOf = (tag: string, name: string): string | undefined => {
  const match = new RegExp(`\\s${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`).exec(tag);
  return match ? (match[1] ?? match[2]) : undefined;
};

const skipMarkup = (xml: string, from: number, path: string): number => {
  let start = xml.indexOf('<', from);
  while (start >= 0) {
    const terminator = xml.startsWith('<!--', start)
      ? '-->'
      : xml.startsWith('<![CDATA[', start)
        ? ']]>'
        : xml.startsWith('<?', start)
          ? '?>'
          : '';
    if (!terminator) return start;
    const end = xml.indexOf(terminator, start + 2);
    if (end < 0) throw malformed(path, 'unterminated markup');
    start = xml.indexOf('<', end + terminator.length);
  }
  return -1;
};

export const readTag = (xml: string, from: number, path: string): XmlTag | undefined => {
  const start = skipMarkup(xml, from, path);
  if (start < 0) return undefined;
  const closing = xml.charCodeAt(start + 1) === 47;
  let cursor = start + (closing ? 2 : 1);
  const nameStart = cursor;
  for (; cursor < xml.length; cursor++) {
    const code = xml.charCodeAt(cursor);
    if (code <= 32 || code === 47 || code === 62) break;
  }
  const name = xml.slice(nameStart, cursor);
  let quote = 0;
  for (; cursor < xml.length; cursor++) {
    const code = xml.charCodeAt(cursor);
    if (quote) {
      if (code === quote) quote = 0;
    } else if (code === 34 || code === 39) {
      quote = code;
    } else if (code === 62) {
      break;
    }
  }
  if (cursor >= xml.length) throw malformed(path, `<${name}> is not terminated`);
  return {
    start,
    end: cursor + 1,
    name,
    closing,
    selfClosing: !closing && xml.charCodeAt(cursor - 1) === 47,
  };
};

const nextTag = (xml: string, from: number, path: string, inside: string): XmlTag => {
  const tag = readTag(xml, from, path);
  if (!tag) throw malformed(path, `<${inside}> is not closed`);
  return tag;
};

export const rootPrefixOf = (xml: string, path: string): string => {
  const root = readTag(xml, 0, path);
  if (!root || root.closing) throw malformed(path, 'no root element');
  const colon = root.name.indexOf(':');
  return colon > 0 ? root.name.slice(0, colon + 1) : '';
};

export const parseCellReference = (reference: string): { row: number; col: number } | undefined => {
  const match = CELL_REFERENCE.exec(reference);
  if (!match) return undefined;
  return { row: Number(match[2]) - 1, col: columnLetterToIndex(match[1].toUpperCase()) };
};

const readCell = (
  xml: string,
  open: XmlTag,
  cellName: string,
  previousCol: number,
  path: string
): CellNode => {
  const openText = xml.slice(open.start, open.end);
  const reference = attributeOf(openText, 'r');
  const col = reference === undefined ? previousCol + 1 : parseCellReference(reference)?.col;
  if (col === undefined) throw malformed(path, `cell reference "${reference}" is not valid`);
  let end = open.end;
  let inner = '';
  if (!open.selfClosing) {
    let tag = nextTag(xml, open.end, path, cellName);
    while (!(tag.closing && tag.name === cellName)) tag = nextTag(xml, tag.end, path, cellName);
    inner = xml.slice(open.end, tag.start);
    end = tag.end;
  }
  return {
    start: open.start,
    end,
    nameEnd: open.start + 1 + cellName.length,
    col,
    explicitRef: reference !== undefined,
    style: attributeOf(openText, 's'),
    type: attributeOf(openText, 't'),
    inner,
  };
};

const readRow = (
  xml: string,
  open: XmlTag,
  prefix: string,
  previousRow: number,
  path: string
): RowNode => {
  const reference = attributeOf(xml.slice(open.start, open.end), 'r');
  const index = reference === undefined ? previousRow + 1 : Number(reference) - 1;
  if (!Number.isInteger(index) || index < 0) {
    throw malformed(path, `row number "${reference}" is not valid`);
  }
  const row: RowNode = {
    start: open.start,
    openEnd: open.end,
    end: open.end,
    index,
    explicitRef: reference !== undefined,
    selfClosing: open.selfClosing,
    cells: [],
  };
  if (open.selfClosing) return row;
  const rowName = `${prefix}row`;
  const cellName = `${prefix}c`;
  let cursor = open.end;
  for (;;) {
    const tag = nextTag(xml, cursor, path, rowName);
    cursor = tag.end;
    if (tag.closing && tag.name === rowName) break;
    if (tag.closing || tag.name !== cellName) continue;
    const previous = row.cells[row.cells.length - 1];
    const cell = readCell(xml, tag, cellName, previous ? previous.col : -1, path);
    row.cells.push(cell);
    cursor = cell.end;
  }
  row.end = cursor;
  return row;
};

export const scanSheet = (xml: string, path: string): SheetNode | undefined => {
  const prefix = rootPrefixOf(xml, path);
  const dataName = `${prefix}sheetData`;
  const dimensionName = `${prefix}dimension`;
  let dimension: SheetNode['dimension'];
  let tag = readTag(xml, 0, path);
  while (tag && (tag.closing || tag.name !== dataName)) {
    if (!tag.closing && tag.name === dimensionName) {
      const ref = attributeOf(xml.slice(tag.start, tag.end), 'ref');
      if (ref) dimension = { start: tag.start, end: tag.end, ref };
    }
    tag = readTag(xml, tag.end, path);
  }
  if (!tag) return undefined;

  const sheet: SheetNode = {
    prefix,
    dataStart: tag.start,
    dataEnd: tag.end,
    dataCloseStart: tag.end,
    dataSelfClosing: tag.selfClosing,
    rows: [],
    dimension,
  };
  if (tag.selfClosing) return sheet;

  const rowName = `${prefix}row`;
  let cursor = tag.end;
  for (;;) {
    tag = nextTag(xml, cursor, path, dataName);
    cursor = tag.end;
    if (tag.closing && tag.name === dataName) break;
    if (tag.closing || tag.name !== rowName) continue;
    const previous = sheet.rows[sheet.rows.length - 1];
    const row = readRow(xml, tag, prefix, previous ? previous.index : -1, path);
    sheet.rows.push(row);
    cursor = row.end;
  }
  sheet.dataCloseStart = tag.start;
  sheet.dataEnd = tag.end;
  return sheet;
};

const rebuildRowOpen = (xml: string, row: RowNode, prefix: string): string => {
  const nameEnd = row.start + 1 + `${prefix}row`.length;
  const attributes = xml
    .slice(nameEnd, row.openEnd - (row.selfClosing ? 2 : 1))
    .replace(/\sspans\s*=\s*(?:"[^"]*"|'[^']*')/, '');
  const reference = row.explicitRef ? '' : ` r="${row.index + 1}"`;
  return `<${prefix}row${reference}${attributes}>`;
};

const expandedDimension = (ref: string, writes: Array<CellWrite<unknown>>): string | undefined => {
  let range: CellRange;
  try {
    range = parseRange(ref);
  } catch {
    return undefined;
  }
  const { start, end } = range;
  const original = formatRange(range);
  for (const { row, col } of writes) {
    start.row = Math.min(start.row, row);
    start.col = Math.min(start.col, col);
    end.row = Math.max(end.row, row);
    end.col = Math.max(end.col, col);
  }
  const expanded = formatRange({ start, end });
  return expanded === original ? undefined : expanded;
};

const firstAfter = <T>(items: T[], position: number, positionOf: (item: T) => number) => {
  let low = 0;
  let high = items.length;
  while (low < high) {
    const middle = (low + high) >> 1;
    if (positionOf(items[middle]) > position) high = middle;
    else low = middle + 1;
  }
  return items[low];
};

export const applySplices = (xml: string, splices: Splice[]): string => {
  splices.sort((a, b) => a.start - b.start || a.order - b.order);
  let output = '';
  let cursor = 0;
  for (const splice of splices) {
    output += xml.slice(cursor, splice.start) + splice.text;
    cursor = splice.end;
  }
  return output + xml.slice(cursor);
};

export const writeCells = <T>(
  xml: string,
  sheet: SheetNode,
  writes: Array<CellWrite<T>>,
  render: (cell: RenderedCell<T>) => string
): string => {
  const { prefix } = sheet;
  const rowName = `${prefix}row`;
  const writesByRow = new Map<number, Array<CellWrite<T>>>();
  for (const write of writes) {
    const list = writesByRow.get(write.row);
    if (list) list.push(write);
    else writesByRow.set(write.row, [write]);
  }
  const rowsByIndex = new Map(sheet.rows.map(row => [row.index, row]));
  const rebuiltRows = new Set<RowNode>();
  const splices: Splice[] = [];
  const newRows: Splice[] = [];

  for (const [rowIndex, rowWrites] of writesByRow) {
    rowWrites.sort((a, b) => a.col - b.col);
    const order = rowIndex * MAX_COLUMNS;
    const row = rowsByIndex.get(rowIndex);

    if (!row) {
      const next = firstAfter(sheet.rows, rowIndex, candidate => candidate.index);
      const position = next ? next.start : sheet.dataCloseStart;
      const cells = rowWrites.map(write => render(write)).join('');
      newRows.push({
        start: position,
        end: position,
        order,
        text: `<${rowName} r="${rowIndex + 1}">${cells}</${rowName}>`,
      });
      continue;
    }

    if (row.selfClosing) {
      const cells = rowWrites.map(write => render(write)).join('');
      rebuiltRows.add(row);
      splices.push({
        start: row.start,
        end: row.end,
        order,
        text: `${rebuildRowOpen(xml, row, prefix)}${cells}</${rowName}>`,
      });
      continue;
    }

    const cellsByCol = new Map(row.cells.map(cell => [cell.col, cell]));
    const replaced = new Set<CellNode>();
    let insertsCells = false;
    for (const write of rowWrites) {
      const existing = cellsByCol.get(write.col);
      const text = render({ ...write, existing });
      if (existing) {
        replaced.add(existing);
        splices.push({ start: existing.start, end: existing.end, order: order + write.col, text });
        continue;
      }
      insertsCells = true;
      const next = firstAfter(row.cells, write.col, cell => cell.col);
      const last = row.cells[row.cells.length - 1];
      const position = next ? next.start : last ? last.end : row.openEnd;
      splices.push({ start: position, end: position, order: order + write.col, text });
    }

    if (insertsCells) {
      rebuiltRows.add(row);
      splices.push({
        start: row.start,
        end: row.openEnd,
        order: order - 0.5,
        text: rebuildRowOpen(xml, row, prefix),
      });
      for (const cell of row.cells) {
        if (cell.explicitRef || replaced.has(cell)) continue;
        splices.push({
          start: cell.nameEnd,
          end: cell.nameEnd,
          order: 0,
          text: ` r="${indexToCoordinate(rowIndex, cell.col)}"`,
        });
      }
    }
  }

  if (newRows.length) {
    for (const row of sheet.rows) {
      if (row.explicitRef || rebuiltRows.has(row)) continue;
      splices.push({
        start: row.start,
        end: row.openEnd,
        order: row.index * MAX_COLUMNS - 0.5,
        text: rebuildRowOpen(xml, row, prefix).replace(/>$/, row.selfClosing ? '/>' : '>'),
      });
    }
    if (sheet.dataSelfClosing) {
      newRows.sort((a, b) => a.order - b.order);
      splices.push({
        start: sheet.dataStart,
        end: sheet.dataEnd,
        order: 0,
        text: `<${prefix}sheetData>${newRows.map(row => row.text).join('')}</${prefix}sheetData>`,
      });
    } else {
      splices.push(...newRows);
    }
  }

  const dimension = sheet.dimension;
  const expanded = dimension && expandedDimension(dimension.ref, writes);
  if (dimension && expanded) {
    splices.push({
      start: dimension.start,
      end: dimension.end,
      order: 0,
      text: xml
        .slice(dimension.start, dimension.end)
        .replace(/(\sref\s*=\s*)(?:"[^"]*"|'[^']*')/, `$1"${expanded}"`),
    });
  }

  return applySplices(xml, splices);
};
