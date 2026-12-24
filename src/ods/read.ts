import { ExcelBridgeError, invalidInput, limitExceeded } from '../core/errors';
import { extractParts } from '../core/zip-manager';
import type { PartBudget } from '../core/zip-manager';
import { toBytes } from '../core/package-paths';
import { resolveLimits } from '../core/reader-limits';
import type { ExcelReaderOptions, ReaderLimitOptions } from '../core/reader-limits';
import { EXCEL_LIMITS, isDate, parseIsoDate } from '../core/date-utils';
import { indexToCoordinate } from '../core/cell-ref';
import { isRowHeight } from '../core/row-height';
import { BORDER_SIDES } from '../core/borders';
import type { BorderLine, BorderLines, BorderStyleName, ParsedBorder } from '../core/borders';
import type { CellStyle, Note } from '../core/types';
import { parseXmlElement } from '../reader/xml';
import type { XmlElement } from '../reader/xml';
import type { ParsedCell, ParsedRow, ParsedSheet, ParsedWorkbook } from '../reader';
import { openFormulaToExcel } from './formula';
import { dataStyleFormat, isDateDataStyle } from './number-format';
import { POINTS_PER_WIDTH_UNIT, lengthInPoints, roundTo } from './units';

type CellContent = Pick<ParsedCell, 'type' | 'value' | 'formula'>;
type ParsedStyle = CellStyle<ParsedBorder>;

interface Segment {
  column: number;
  count: number;
  content?: CellContent;
  style?: string;
  columnSpan: number;
  rowSpan: number;
  note?: Note;
}

interface Band {
  start: number;
  end: number;
  style?: string;
  hidden: boolean;
  level: number;
  cellStyle?: string;
}

interface SheetState {
  data: ParsedRow[];
  styles: Record<string, ParsedStyle>;
  mergeCells: string[];
  notes: Note[];
  columns: Band[];
  rows: Band[];
  row: number;
  lastRow: number;
  lastColumn: number;
}

const PARTS = ['content.xml', 'styles.xml', 'meta.xml', 'settings.xml', 'META-INF/manifest.xml'];
const MAX_OUTLINE_LEVEL = 7;
const MAX_STYLE_DEPTH = 16;
const MS_PER_DAY = 86_400_000;
const DEFAULT_NULL_DATE = [1899, 12, 30];
const ERROR_TEXT = /^(?:#\S+|Err:\d+)$/;
const DURATION =
  /^(-)?P(?:(\d+(?:\.\d+)?)D)?(?:T(?:(\d+(?:\.\d+)?)H)?(?:(\d+(?:\.\d+)?)M)?(?:(\d+(?:\.\d+)?)S)?)?$/;
const HEX_COLOR = /^#[0-9a-f]{6}$/i;
const RAW_SPACE = /[ \t\r\n]+/g;
const CELL_ELEMENTS = ['table:table-cell', 'table:covered-table-cell'];
const CONTAINERS = [
  'table:table-rows',
  'table:table-header-rows',
  'table:table-columns',
  'table:table-header-columns',
];
const PROPERTY_SECTIONS: Record<string, string> = {
  'style:table-cell-properties': 'c',
  'style:paragraph-properties': 'p',
  'style:text-properties': 't',
  'style:table-column-properties': 'c',
  'style:table-row-properties': 'c',
  'style:table-properties': 'c',
};

const elementsOf = (node: XmlElement | undefined): XmlElement[] =>
  node ? node.children.filter((child): child is XmlElement => typeof child !== 'string') : [];

const childNamed = (node: XmlElement | undefined, name: string): XmlElement | undefined =>
  elementsOf(node).find(child => child.name === name);

const textOf = (node: XmlElement | undefined): string =>
  node
    ? node.children.map(child => (typeof child === 'string' ? child : textOf(child))).join('')
    : '';

const countOf = (value: string | undefined): number => {
  const count = Number(value);
  return Number.isInteger(count) && count > 1 ? count : 1;
};

const failureCode = (error: unknown) =>
  error instanceof ExcelBridgeError && error.code !== 'INVALID_INPUT' ? error.code : 'INVALID_FILE';

const parsePart = (path: string, xml: string): XmlElement => {
  try {
    return parseXmlElement(xml);
  } catch (error) {
    throw new ExcelBridgeError(failureCode(error), `${path}: ${(error as Error).message}`, {
      cause: error,
    });
  }
};

const unquoteFamily = (family: string): string => family.trim().replace(/^(['"])(.*)\1$/, '$2');

const hexColor = (value: string | undefined): string | undefined =>
  value !== undefined && HEX_COLOR.test(value) ? value.toUpperCase() : undefined;

const borderLine = (value: string | undefined): BorderLine | undefined => {
  if (!value) return undefined;
  let width = 0.75;
  let kind = 'solid';
  let color: string | undefined;
  for (const token of value.trim().split(/\s+/)) {
    const points = lengthInPoints(token);
    if (points !== undefined) width = points;
    else if (HEX_COLOR.test(token)) color = token.toUpperCase();
    else if (token === 'thin' || token === 'medium' || token === 'thick') {
      width = token === 'thin' ? 0.75 : token === 'medium' ? 1.5 : 2.5;
    } else kind = token;
  }
  if (kind === 'none' || kind === 'hidden' || width <= 0) return undefined;
  const heavy = width >= 1.25;
  const style: BorderStyleName =
    kind === 'double'
      ? 'double'
      : kind === 'dotted'
        ? 'dotted'
        : kind === 'dashed'
          ? heavy
            ? 'mediumDashed'
            : 'dashed'
          : kind === 'dash-dot'
            ? heavy
              ? 'mediumDashDot'
              : 'dashDot'
            : kind === 'dash-dot-dot'
              ? heavy
                ? 'mediumDashDotDot'
                : 'dashDotDot'
              : width >= 2.25
                ? 'thick'
                : heavy
                  ? 'medium'
                  : 'thin';
  return color && color !== '#000000' ? { style, color } : { style };
};

const bordersOf = (properties: Record<string, string>): ParsedBorder | undefined => {
  const lines: BorderLines = {};
  let plain = 0;
  for (const side of BORDER_SIDES) {
    const line = borderLine(properties[`c:fo:border-${side}`] ?? properties['c:fo:border']);
    if (!line) continue;
    lines[side] = line;
    if (line.style === 'thin' && !line.color) plain += 1;
  }
  const up = borderLine(properties['c:style:diagonal-bl-tr']);
  const down = borderLine(properties['c:style:diagonal-tl-br']);
  if (up || down) {
    lines.diagonal = (up ?? down) as BorderLine;
    if (up) lines.diagonalUp = true;
    if (down) lines.diagonalDown = true;
  }
  if (plain === 4 && !lines.diagonal) return true;
  return Object.keys(lines).length > 0 ? lines : undefined;
};

const copyStyle = (style: ParsedStyle): ParsedStyle => {
  const copy = { ...style };
  if (typeof style.border === 'object') {
    const border: BorderLines = { ...style.border };
    for (const side of [...BORDER_SIDES, 'diagonal'] as const) {
      const line = style.border[side];
      if (line) border[side] = { ...line };
    }
    copy.border = border;
  }
  return copy;
};

class StyleCatalog {
  private readonly named = new Map<string, XmlElement>();
  private readonly fonts = new Map<string, string>();
  private readonly cellStyles = new Map<string, ParsedStyle | undefined>();
  private readonly resolved = new Map<string, Record<string, string>>();
  private readonly dateStyles = new Map<string, boolean>();
  private commonLoaded = false;

  constructor(
    content: XmlElement,
    private readonly loadCommon: () => XmlElement | undefined
  ) {
    this.collect(content, 'office:automatic-styles');
  }

  private collect(document: XmlElement, ...sections: string[]): void {
    for (const declaration of elementsOf(childNamed(document, 'office:font-face-decls'))) {
      const name = declaration.attributes['style:name'];
      const family = declaration.attributes['svg:font-family'];
      if (name !== undefined && !this.fonts.has(name)) {
        this.fonts.set(name, family ? unquoteFamily(family) : name);
      }
    }
    for (const section of sections) {
      for (const style of elementsOf(childNamed(document, section))) {
        const name = style.attributes['style:name'];
        if (name === undefined) continue;
        const key = this.keyOf(
          style.name === 'style:style' ? style.attributes['style:family'] : '',
          name
        );
        if (!this.named.has(key)) this.named.set(key, style);
      }
    }
  }

  private keyOf(family: string | undefined, name: string): string {
    return `${family ?? ''}\u0000${name}`;
  }

  find(family: string, name: string | undefined): XmlElement | undefined {
    if (name === undefined) return undefined;
    const key = this.keyOf(family, name);
    if (!this.named.has(key) && !this.commonLoaded) {
      this.commonLoaded = true;
      const common = this.loadCommon();
      if (common) this.collect(common, 'office:styles', 'office:automatic-styles');
    }
    return this.named.get(key);
  }

  properties(family: string, name: string | undefined): Record<string, string> {
    if (name === undefined) return {};
    const key = this.keyOf(family, name);
    let properties = this.resolved.get(key);
    if (!properties) {
      properties = this.resolve(family, name);
      this.resolved.set(key, properties);
    }
    return properties;
  }

  private resolve(family: string, name: string): Record<string, string> {
    const chain: XmlElement[] = [];
    let style = this.find(family, name);
    while (style && chain.length < MAX_STYLE_DEPTH && !chain.includes(style)) {
      chain.push(style);
      style = this.find(family, style.attributes['style:parent-style-name']);
    }
    const properties: Record<string, string> = {};
    for (const entry of chain.reverse()) {
      const dataStyle = entry.attributes['style:data-style-name'];
      if (dataStyle !== undefined) properties.dataStyle = dataStyle;
      for (const section of elementsOf(entry)) {
        const prefix = PROPERTY_SECTIONS[section.name];
        if (!prefix) continue;
        for (const [attribute, value] of Object.entries(section.attributes)) {
          properties[`${prefix}:${attribute}`] = value;
        }
      }
    }
    return properties;
  }

  isDateCell(name: string | undefined): boolean {
    if (name === undefined) return false;
    let isDate = this.dateStyles.get(name);
    if (isDate === undefined) {
      isDate = isDateDataStyle(this.find('', this.properties('table-cell', name).dataStyle));
      this.dateStyles.set(name, isDate);
    }
    return isDate;
  }

  cellStyle(name: string | undefined): ParsedStyle | undefined {
    if (name === undefined) return undefined;
    if (!this.cellStyles.has(name)) this.cellStyles.set(name, this.decode(name));
    return this.cellStyles.get(name);
  }

  private decode(name: string): ParsedStyle | undefined {
    const properties = this.properties('table-cell', name);
    const style: ParsedStyle = {};
    const weight = properties['t:fo:font-weight'];
    if (weight === 'bold' || Number(weight) >= 600) style.bold = true;
    const fontStyle = properties['t:fo:font-style'];
    if (fontStyle === 'italic' || fontStyle === 'oblique') style.italic = true;
    const underline = properties['t:style:text-underline-style'];
    if (underline && underline !== 'none') style.underline = true;
    const strike = properties['t:style:text-line-through-style'];
    if (strike && strike !== 'none') style.strike = true;
    const color = hexColor(properties['t:fo:color']);
    if (color) style.color = color;
    const size = lengthInPoints(properties['t:fo:font-size']);
    if (size !== undefined && size > 0) style.fontSize = roundTo(size, 2);
    const fontName = properties['t:style:font-name'];
    const fontFamily = properties['t:fo:font-family'];
    const font = fontName !== undefined ? (this.fonts.get(fontName) ?? fontName) : fontFamily;
    if (font) style.fontName = unquoteFamily(font);
    const background = hexColor(properties['c:fo:background-color']);
    if (background) style.background = background;
    const border = bordersOf(properties);
    if (border) style.border = border;
    const align = properties['p:fo:text-align'];
    if (properties['c:style:text-align-source'] !== 'value-type') {
      if (align === 'start' || align === 'left') style.align = 'left';
      else if (align === 'center') style.align = 'center';
      else if (align === 'end' || align === 'right') style.align = 'right';
    }
    const vertical = properties['c:style:vertical-align'];
    if (vertical === 'top' || vertical === 'middle' || vertical === 'bottom') {
      style.verticalAlign = vertical;
    }
    if (properties['c:fo:wrap-option'] === 'wrap') style.wrapText = true;
    const angle = Math.round(parseFloat(properties['c:style:rotation-angle'] ?? ''));
    if (properties['c:style:direction'] === 'ttb') style.textRotation = 255;
    else if (angle > 0 && angle <= 90) style.textRotation = angle;
    else if (angle >= 270 && angle < 360) style.textRotation = angle - 360;
    if (properties['c:style:shrink-to-fit'] === 'true') style.shrinkToFit = true;
    const dataStyle = this.find('', properties.dataStyle);
    const numberFormat =
      dataStyle?.name.startsWith('number:') &&
      dataStyleFormat(dataStyle, mapped => this.find('', mapped));
    if (numberFormat) style.numberFormat = numberFormat;
    return Object.keys(style).length > 0 ? style : undefined;
  }
}

const dateFromSerial = (serial: number, nullDate: number[]): Date | undefined => {
  const [year, month, day] = nullDate;
  const utc = new Date(Date.UTC(year, month - 1, day) + Math.round(serial * MS_PER_DAY));
  const date = new Date(
    utc.getUTCFullYear(),
    utc.getUTCMonth(),
    utc.getUTCDate(),
    utc.getUTCHours(),
    utc.getUTCMinutes(),
    utc.getUTCSeconds(),
    utc.getUTCMilliseconds()
  );
  return isDate(date) ? date : undefined;
};

const durationDays = (value: string | undefined): number | undefined => {
  const match = value === undefined ? null : DURATION.exec(value.trim());
  if (!match) return undefined;
  const [, negative, days = '0', hours = '0', minutes = '0', seconds = '0'] = match;
  const total =
    Number(days) + Number(hours) / 24 + Number(minutes) / 1440 + Number(seconds) / 86400;
  return negative ? -total : total;
};

interface ReadContext {
  limits: Required<ReaderLimitOptions>;
  styles: StyleCatalog;
  nullDate: number[];
  readsNotes: boolean;
  budget: number;
  expandedSpaces: number;
}

const takeCells = (context: ReadContext, count: number): void => {
  context.budget += count;
  if (context.budget > context.limits.maxCells) {
    throw limitExceeded(
      'maxCells',
      context.limits.maxCells,
      `Workbook has at least ${context.budget} cells, counting repeated cells, merged ranges, notes and the empty cells that pad rows`
    );
  }
};

const paragraphText = (paragraph: XmlElement, context: ReadContext): string => {
  let text = '';
  let rawSpaceAtEnd = true;
  const visit = (node: XmlElement) => {
    for (const child of node.children) {
      if (typeof child === 'string') {
        let piece = child.replace(RAW_SPACE, ' ');
        if (rawSpaceAtEnd && piece.startsWith(' ')) piece = piece.slice(1);
        if (piece) {
          text += piece;
          rawSpaceAtEnd = piece.endsWith(' ');
        }
      } else if (child.name === 'text:s') {
        const count = countOf(child.attributes['text:c']);
        context.expandedSpaces += count;
        if (context.expandedSpaces > context.limits.maxPartBytes) {
          throw limitExceeded(
            'maxPartBytes',
            context.limits.maxPartBytes,
            `Repeated spaces in text expand to ${context.expandedSpaces} characters`
          );
        }
        text += ' '.repeat(count);
        rawSpaceAtEnd = false;
      } else if (child.name === 'text:tab' || child.name === 'text:line-break') {
        text += child.name === 'text:tab' ? '\t' : '\n';
        rawSpaceAtEnd = false;
      } else if (!child.name.startsWith('office:annotation')) {
        visit(child);
      }
    }
  };
  visit(paragraph);
  return rawSpaceAtEnd && text.endsWith(' ') ? text.slice(0, -1) : text;
};

const paragraphsOf = (node: XmlElement, context: ReadContext): string[] | undefined => {
  const paragraphs = elementsOf(node).filter(
    child => child.name === 'text:p' || child.name === 'text:h'
  );
  return paragraphs.length > 0
    ? paragraphs.map(paragraph => paragraphText(paragraph, context))
    : undefined;
};

const contentOf = (
  cell: XmlElement,
  style: string | undefined,
  context: ReadContext
): CellContent | undefined => {
  const attributes = cell.attributes;
  const formulaText = attributes['table:formula'];
  const formula = formulaText === undefined ? undefined : openFormulaToExcel(formulaText);
  const withFormula = (content: CellContent): CellContent =>
    formula ? { ...content, formula } : content;
  const type = attributes['office:value-type'] ?? attributes['calcext:value-type'];
  const paragraphs = () => paragraphsOf(cell, context);

  if (attributes['calcext:value-type'] === 'error') {
    const shown = (paragraphs() ?? []).join('\n');
    const value = ERROR_TEXT.test(shown) ? shown : '#VALUE!';
    return formula === value ? { type: 'error', value } : withFormula({ type: 'error', value });
  }

  switch (type) {
    case 'float':
    case 'percentage':
    case 'currency': {
      const raw = attributes['office:value'] ?? '';
      const number = raw.trim() === '' ? NaN : Number(raw);
      if (!Number.isFinite(number)) return withFormula({ type: 'error', value: '#NUM!' });
      if (context.styles.isDateCell(style)) {
        const date = dateFromSerial(number, context.nullDate);
        if (date) return withFormula({ type: 'date', value: date });
      }
      return withFormula({ type: 'number', value: number });
    }
    case 'date': {
      const raw = attributes['office:date-value'] ?? '';
      const date = parseIsoDate(raw.trim());
      return withFormula(
        date
          ? { type: 'date', value: date }
          : { type: 'string', value: (paragraphs() ?? [raw]).join('\n') }
      );
    }
    case 'time': {
      const days = durationDays(attributes['office:time-value']);
      if (days === undefined) {
        return withFormula({ type: 'string', value: (paragraphs() ?? ['']).join('\n') });
      }
      const date = days >= 0 ? dateFromSerial(days, context.nullDate) : undefined;
      return withFormula(date ? { type: 'date', value: date } : { type: 'number', value: days });
    }
    case 'boolean': {
      const raw = attributes['office:boolean-value'];
      return withFormula({ type: 'boolean', value: raw === 'true' || raw === '1' });
    }
    case 'string':
      return withFormula({
        type: 'string',
        value: attributes['office:string-value'] ?? (paragraphs() ?? []).join('\n'),
      });
  }
  const text = paragraphs();
  if (text) return withFormula({ type: 'string', value: text.join('\n') });
  return formula ? { type: 'empty', value: null, formula } : undefined;
};

const noteOf = (cell: XmlElement, context: ReadContext): Note | undefined => {
  if (!context.readsNotes) return undefined;
  const annotation = childNamed(cell, 'office:annotation');
  if (!annotation) return undefined;
  const author = textOf(childNamed(annotation, 'dc:creator')).trim();
  return {
    cell: '',
    text: (paragraphsOf(annotation, context) ?? []).join('\n'),
    ...(author ? { author } : {}),
    ...(annotation.attributes['office:display'] === 'true' ? { visible: true } : {}),
  };
};

const bandAt = (bands: Band[], index: number): Band | undefined => {
  let low = 0;
  let high = bands.length - 1;
  while (low <= high) {
    const middle = (low + high) >> 1;
    const band = bands[middle];
    if (index < band.start) high = middle - 1;
    else if (index > band.end) low = middle + 1;
    else return band;
  }
  return undefined;
};

const outsideGrid = (row: number, column: number): ExcelBridgeError =>
  new ExcelBridgeError(
    'INVALID_FILE',
    `Cell ${column + 1} of row ${row + 1} is outside the grid of ${EXCEL_LIMITS.MAX_ROWS} rows and ${EXCEL_LIMITS.MAX_COLS} columns`
  );

const readRow = (row: XmlElement, level: number, sheet: SheetState, context: ReadContext): void => {
  const attributes = row.attributes;
  const copies = countOf(attributes['table:number-rows-repeated']);
  const first = sheet.row;
  sheet.row += copies;
  const visibility = attributes['table:visibility'];
  const hidden = visibility === 'collapse' || visibility === 'filter';
  if (attributes['table:style-name'] !== undefined || hidden || level > 0) {
    sheet.rows.push({
      start: first,
      end: first + copies - 1,
      style: attributes['table:style-name'],
      hidden,
      level,
    });
  }
  const rowDefault = attributes['table:default-cell-style-name'];
  const segments: Segment[] = [];
  let column = 0;
  let width = 0;
  for (const cell of elementsOf(row)) {
    if (!CELL_ELEMENTS.includes(cell.name)) continue;
    const count = countOf(cell.attributes['table:number-columns-repeated']);
    const style =
      cell.attributes['table:style-name'] ?? rowDefault ?? bandAt(sheet.columns, column)?.cellStyle;
    const content = contentOf(cell, style, context);
    const columnSpan = countOf(cell.attributes['table:number-columns-spanned']);
    const rowSpan = countOf(cell.attributes['table:number-rows-spanned']);
    const note = noteOf(cell, context);
    if (content || columnSpan > 1 || rowSpan > 1 || note || cell.attributes['table:style-name']) {
      segments.push({ column, count, content, style, columnSpan, rowSpan, note });
    }
    if (content) width = column + count;
    column += count;
  }

  for (const segment of segments) {
    const extras = (segment.columnSpan > 1 || segment.rowSpan > 1 ? 1 : 0) + (segment.note ? 1 : 0);
    if (extras === 0) continue;
    takeCells(context, extras * segment.count * copies);
    for (
      let rowIndex = first;
      rowIndex < first + copies && rowIndex < EXCEL_LIMITS.MAX_ROWS;
      rowIndex++
    ) {
      for (let offset = 0; offset < segment.count; offset++) {
        const columnIndex = segment.column + offset;
        if (columnIndex >= EXCEL_LIMITS.MAX_COLS) break;
        const coordinate = indexToCoordinate(rowIndex, columnIndex);
        if (segment.note) sheet.notes.push({ ...segment.note, cell: coordinate });
        const lastRow = Math.min(rowIndex + segment.rowSpan, EXCEL_LIMITS.MAX_ROWS) - 1;
        const lastColumn = Math.min(columnIndex + segment.columnSpan, EXCEL_LIMITS.MAX_COLS) - 1;
        if (segment.columnSpan > 1 || segment.rowSpan > 1) {
          sheet.mergeCells.push(`${coordinate}:${indexToCoordinate(lastRow, lastColumn)}`);
        }
        sheet.lastRow = Math.max(sheet.lastRow, lastRow);
        sheet.lastColumn = Math.max(sheet.lastColumn, lastColumn);
      }
    }
  }

  if (width === 0) return;
  takeCells(context, width * copies);
  if (first + copies > EXCEL_LIMITS.MAX_ROWS || width > EXCEL_LIMITS.MAX_COLS) {
    throw outsideGrid(
      Math.min(first + copies, EXCEL_LIMITS.MAX_ROWS + 1) - 1,
      Math.min(width, EXCEL_LIMITS.MAX_COLS + 1) - 1
    );
  }
  sheet.lastRow = Math.max(sheet.lastRow, first + copies - 1);
  sheet.lastColumn = Math.max(sheet.lastColumn, width - 1);
  for (let rowIndex = first; rowIndex < first + copies; rowIndex++) {
    const cells: ParsedRow = [];
    let next = 0;
    const pad = (until: number) => {
      for (; next < until; next++) {
        const style = context.styles.cellStyle(
          rowDefault ?? bandAt(sheet.columns, next)?.cellStyle
        );
        if (style) sheet.styles[`${rowIndex}-${next}`] = copyStyle(style);
        cells.push({
          coordinate: indexToCoordinate(rowIndex, next),
          rowIndex,
          columnIndex: next,
          type: 'empty',
          value: null,
        });
      }
    };
    for (const segment of segments) {
      if (segment.column >= width) break;
      pad(segment.column);
      const style = context.styles.cellStyle(segment.style);
      const end = Math.min(segment.column + segment.count, width);
      for (; next < end; next++) {
        const content = segment.content ?? { type: 'empty', value: null };
        cells.push({
          coordinate: indexToCoordinate(rowIndex, next),
          rowIndex,
          columnIndex: next,
          ...content,
          ...(content.value instanceof Date ? { value: new Date(content.value) } : {}),
        } as ParsedCell);
        if (style) sheet.styles[`${rowIndex}-${next}`] = copyStyle(style);
      }
    }
    pad(width);
    sheet.data[rowIndex] = cells;
  }
};

const readBands = (
  container: XmlElement,
  level: number,
  sheet: SheetState,
  context: ReadContext,
  columnPosition: { next: number }
): void => {
  for (const element of elementsOf(container)) {
    if (element.name === 'table:table-row') {
      readRow(element, level, sheet, context);
    } else if (element.name === 'table:table-column') {
      const count = countOf(element.attributes['table:number-columns-repeated']);
      const start = columnPosition.next;
      columnPosition.next += count;
      if (start >= EXCEL_LIMITS.MAX_COLS) continue;
      sheet.columns.push({
        start,
        end: Math.min(start + count, EXCEL_LIMITS.MAX_COLS) - 1,
        style: element.attributes['table:style-name'],
        hidden: element.attributes['table:visibility'] === 'collapse',
        level,
        cellStyle: element.attributes['table:default-cell-style-name'],
      });
    } else if (
      element.name === 'table:table-row-group' ||
      element.name === 'table:table-column-group'
    ) {
      readBands(element, level + 1, sheet, context, columnPosition);
    } else if (CONTAINERS.includes(element.name)) {
      readBands(element, level, sheet, context, columnPosition);
    }
  }
};

const layoutOf = (sheet: SheetState, context: ReadContext): Partial<ParsedSheet> => {
  const columnWidths: number[] = [];
  const hiddenColumns: number[] = [];
  const columnOutlineLevels: Record<number, number> = {};
  const rowHeights: Record<number, number> = {};
  const hiddenRows: number[] = [];
  const rowOutlineLevels: Record<number, number> = {};
  let hasWidths = false;

  for (const band of sheet.columns) {
    if (band.start > sheet.lastColumn) break;
    const points = lengthInPoints(
      context.styles.properties('table-column', band.style)['c:style:column-width']
    );
    const width = points === undefined ? undefined : roundTo(points / POINTS_PER_WIDTH_UNIT, 2);
    for (let column = band.start; column <= Math.min(band.end, sheet.lastColumn); column++) {
      if (width !== undefined && width <= 255) {
        columnWidths[column] = width;
        hasWidths = true;
      }
      if (band.hidden) hiddenColumns.push(column);
      if (band.level > 0) columnOutlineLevels[column] = Math.min(band.level, MAX_OUTLINE_LEVEL);
    }
  }

  for (const band of sheet.rows) {
    if (band.start > sheet.lastRow) break;
    const properties = context.styles.properties('table-row', band.style);
    const points = lengthInPoints(properties['c:style:row-height']);
    const height =
      points !== undefined && properties['c:style:use-optimal-row-height'] !== 'true'
        ? roundTo(points, 2)
        : undefined;
    for (let row = band.start; row <= Math.min(band.end, sheet.lastRow); row++) {
      if (isRowHeight(height)) rowHeights[row] = height;
      if (band.hidden) hiddenRows.push(row);
      if (band.level > 0) rowOutlineLevels[row] = Math.min(band.level, MAX_OUTLINE_LEVEL);
    }
  }

  const nonEmpty = (record: Record<number, number>) => Object.keys(record).length > 0;
  return {
    ...(hasWidths ? { columnWidths } : {}),
    ...(hiddenColumns.length > 0 ? { hiddenColumns } : {}),
    ...(nonEmpty(columnOutlineLevels) ? { columnOutlineLevels } : {}),
    ...(nonEmpty(rowHeights) ? { rowHeights } : {}),
    ...(hiddenRows.length > 0 ? { hiddenRows } : {}),
    ...(nonEmpty(rowOutlineLevels) ? { rowOutlineLevels } : {}),
  };
};

const configItems = (entry: XmlElement | undefined): Record<string, string> => {
  const items: Record<string, string> = {};
  for (const item of elementsOf(entry)) {
    const name = item.attributes['config:name'];
    if (item.name === 'config:config-item' && name !== undefined) items[name] = textOf(item);
  }
  return items;
};

const freezePanesOf = (
  settings: XmlElement | undefined
): Map<string, ParsedSheet['freezePane']> => {
  const panes = new Map<string, ParsedSheet['freezePane']>();
  const named = (node: XmlElement | undefined, name: string) =>
    elementsOf(node).find(child => child.attributes['config:name'] === name);
  const view = elementsOf(
    named(named(childNamed(settings, 'office:settings'), 'ooo:view-settings'), 'Views')
  )[0];
  for (const table of elementsOf(named(view, 'Tables'))) {
    const items = configItems(table);
    const frozenColumns =
      items.HorizontalSplitMode === '2' ? Number(items.HorizontalSplitPosition) : 0;
    const frozenRows = items.VerticalSplitMode === '2' ? Number(items.VerticalSplitPosition) : 0;
    const column =
      Number.isInteger(frozenColumns) && frozenColumns > 0 && frozenColumns < EXCEL_LIMITS.MAX_COLS
        ? frozenColumns
        : 0;
    const row =
      Number.isInteger(frozenRows) && frozenRows > 0 && frozenRows < EXCEL_LIMITS.MAX_ROWS
        ? frozenRows
        : 0;
    const name = table.attributes['config:name'];
    if (name !== undefined && (row || column)) {
      panes.set(name, { ...(row ? { row } : {}), ...(column ? { col: column } : {}) });
    }
  }
  return panes;
};

const metadataOf = (meta: XmlElement | undefined): ParsedWorkbook['metadata'] => {
  const fields = childNamed(meta, 'office:meta');
  const value = (name: string) => {
    const element = childNamed(fields, name);
    const text = element ? textOf(element).trim() : '';
    return text || undefined;
  };
  const entries = {
    creator: value('meta:initial-creator') ?? value('dc:creator'),
    created: value('meta:creation-date'),
    modified: value('dc:date'),
    title: value('dc:title'),
    subject: value('dc:subject'),
  };
  return Object.fromEntries(Object.entries(entries).filter(([, text]) => text !== undefined));
};

const nullDateOf = (spreadsheet: XmlElement): number[] => {
  const raw = childNamed(childNamed(spreadsheet, 'table:calculation-settings'), 'table:null-date')
    ?.attributes['table:date-value'];
  const match = raw === undefined ? null : /^(\d{4})-(\d{2})-(\d{2})/.exec(raw);
  return match ? match.slice(1).map(Number) : DEFAULT_NULL_DATE;
};

const readsNotesFrom = (option: unknown): boolean => {
  if (option === undefined) return false;
  if ((option as { kind?: unknown } | null)?.kind !== 'readNotes') {
    throw invalidInput('Create notes with readNotes() from excel-bridge');
  }
  return true;
};

export const parseOds = (
  input: Uint8Array | ArrayBuffer,
  options?: ExcelReaderOptions
): ParsedWorkbook => {
  const bytes = toBytes(input, '.ods');
  const limits = resolveLimits(options);
  const readsNotes = readsNotesFrom(options?.notes);
  try {
    const budget: PartBudget = { ...limits, total: 0 };
    const files = extractParts(bytes, path => PARTS.includes(path), budget);
    if (files['META-INF/manifest.xml']?.includes('encryption-data')) {
      throw new ExcelBridgeError(
        'UNSUPPORTED',
        'The spreadsheet is encrypted with a password. Remove the password and save it again'
      );
    }
    if (!files['content.xml']) {
      throw new ExcelBridgeError('INVALID_FILE', 'The file has no content.xml');
    }
    const content = parsePart('content.xml', files['content.xml']);
    const spreadsheet = childNamed(childNamed(content, 'office:body'), 'office:spreadsheet');
    if (!spreadsheet) {
      throw new ExcelBridgeError('INVALID_FILE', 'content.xml does not hold a spreadsheet');
    }
    const tables = elementsOf(spreadsheet).filter(element => element.name === 'table:table');
    if (tables.length > limits.maxSheets) {
      throw limitExceeded('maxSheets', limits.maxSheets, `Workbook has ${tables.length} sheets`);
    }
    const nullDate = nullDateOf(spreadsheet);
    const context: ReadContext = {
      limits,
      styles: new StyleCatalog(content, () =>
        files['styles.xml'] ? parsePart('styles.xml', files['styles.xml']) : undefined
      ),
      nullDate,
      readsNotes,
      budget: 0,
      expandedSpaces: 0,
    };
    const freezePanes = freezePanesOf(
      files['settings.xml'] ? parsePart('settings.xml', files['settings.xml']) : undefined
    );

    const sheets = tables.map((table, index): ParsedSheet => {
      const name = table.attributes['table:name'] ?? `Sheet${index + 1}`;
      const state: SheetState = {
        data: [],
        styles: {},
        mergeCells: [],
        notes: [],
        columns: [],
        rows: [],
        row: 0,
        lastRow: -1,
        lastColumn: -1,
      };
      readBands(table, 0, state, context, { next: 0 });
      const hidden =
        context.styles.properties('table', table.attributes['table:style-name'])[
          'c:table:display'
        ] === 'false';
      const freezePane = freezePanes.get(name);
      return {
        name,
        ...(hidden ? { state: 'hidden' } : {}),
        data: state.data,
        validations: [],
        ...(Object.keys(state.styles).length > 0 ? { styles: state.styles } : {}),
        ...(state.mergeCells.length > 0 ? { mergeCells: state.mergeCells } : {}),
        ...(freezePane ? { freezePane } : {}),
        ...layoutOf(state, context),
        ...(readsNotes && state.notes.length > 0 ? { notes: state.notes } : {}),
      };
    });

    const date1904 = nullDate.join('-') === '1904-1-1';
    return {
      sheets,
      ...(date1904 ? { date1904: true } : {}),
      metadata: metadataOf(
        files['meta.xml'] ? parsePart('meta.xml', files['meta.xml']) : undefined
      ),
    };
  } catch (error) {
    throw new ExcelBridgeError(
      failureCode(error),
      `Failed to parse .ods file: ${error instanceof Error ? error.message : 'Unknown error'}`,
      { cause: error, limit: error instanceof ExcelBridgeError ? error.limit : undefined }
    );
  }
};

export const parseOdsFromFile = async (
  file: Blob,
  options?: ExcelReaderOptions
): Promise<ParsedWorkbook> => {
  if (typeof (file as Partial<Blob> | null)?.arrayBuffer !== 'function') {
    throw invalidInput('Expected a Blob or a File with the .ods bytes');
  }
  return parseOds(await file.arrayBuffer(), options);
};
