import { encodeUtf8 } from '../core/bytes';
import { ExcelBridgeError, invalidInput } from '../core/errors';
import { escapeXml, escapeXmlAttr } from '../core/xml-escape';
import { validateSheetNames } from '../core/sheet-name';
import {
  isDate,
  isDateFormatCode,
  validateCellValue,
  validateColIndex,
  validateRowIndex,
} from '../core/date-utils';
import { isExcelErrorValue, isRichText, splitCell } from '../core/cells';
import { indexToCoordinate, parseRange } from '../core/cell-ref';
import type { CellRange } from '../core/cell-ref';
import { rowIndexes } from '../core/rows';
import { calculateColumnWidths } from '../core/column-width';
import { MAX_ROW_HEIGHT, isRowHeight } from '../core/row-height';
import { BORDER_SIDES, BORDER_STYLES } from '../core/borders';
import type { BorderLine, BorderSide, BorderSides, BorderStyleName } from '../core/borders';
import type { CellStyle, CellValue, Note } from '../core/types';
import type { ExcelData } from '../writer';
import { ODS_CONTENT_TYPE } from './constants';
import { excelToOpenFormula } from './formula';
import { formatToDataStyle } from './number-format';
import { POINTS_PER_WIDTH_UNIT, roundTo } from './units';
import { zip } from '../zip/zip';
import type { ZipFiles } from '../zip/zip';

export interface OdsWriterOptions {
  creator?: string;
  title?: string;
  subject?: string;
}

const NS = {
  office: 'urn:oasis:names:tc:opendocument:xmlns:office:1.0',
  style: 'urn:oasis:names:tc:opendocument:xmlns:style:1.0',
  text: 'urn:oasis:names:tc:opendocument:xmlns:text:1.0',
  table: 'urn:oasis:names:tc:opendocument:xmlns:table:1.0',
  fo: 'urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0',
  number: 'urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0',
  svg: 'urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0',
  dc: 'http://purl.org/dc/elements/1.1/',
  meta: 'urn:oasis:names:tc:opendocument:xmlns:meta:1.0',
  config: 'urn:oasis:names:tc:opendocument:xmlns:config:1.0',
  of: 'urn:oasis:names:tc:opendocument:xmlns:of:1.2',
  calcext: 'urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0',
  loext: 'urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0',
  manifest: 'urn:oasis:names:tc:opendocument:xmlns:manifest:1.0',
};

const XML_DECLARATION = '<?xml version="1.0" encoding="UTF-8"?>\n';
const DEFAULT_FONT = 'Calibri';
const DEFAULT_DATE_FORMAT = 'yyyy-mm-dd';
const DEFAULT_TIME_FORMAT = '[h]:mm:ss';
const MASTER_PAGE = 'Default';
const TIME_ZERO = -2_209_161_600_000;
const FIRST_DATE = -2_208_988_800_000;
const ALIGNMENTS: Record<string, string> = { left: 'start', center: 'center', right: 'end' };
const VERTICAL_ALIGNMENTS = ['top', 'middle', 'bottom'];
const VERTICAL_TEXT = 255;

const BORDER_LINES: Record<BorderStyleName, string> = {
  hair: '0.06pt solid',
  thin: '0.74pt solid',
  medium: '1.76pt solid',
  thick: '2.49pt solid',
  dotted: '0.74pt dotted',
  dashed: '0.74pt dashed',
  mediumDashed: '1.76pt dashed',
  double: '2.6pt double',
  dashDot: '0.74pt dashed',
  dashDotDot: '0.74pt dashed',
  mediumDashDot: '1.76pt dashed',
  mediumDashDotDot: '1.76pt dashed',
  slantDashDot: '1.76pt dashed',
};

const namespaces = (...prefixes: (keyof typeof NS)[]): string =>
  prefixes.map(prefix => ` xmlns:${prefix}="${NS[prefix]}"`).join('');

const hexColor = (color: unknown): string => {
  const match = /^#?([0-9a-f]{3}|[0-9a-f]{6}|[0-9a-f]{8})$/i.exec(String(color));
  if (typeof color !== 'string' || !match) {
    throw invalidInput(`Invalid colour "${String(color)}": use #RGB, #RRGGBB or #AARRGGBB`);
  }
  const digits = match[1];
  const rgb =
    digits.length === 3
      ? digits.replace(/./g, digit => digit + digit)
      : digits.length === 8
        ? digits.slice(2)
        : digits;
  return `#${rgb.toLowerCase()}`;
};

const borderValue = (side: BorderSide | undefined): string | undefined => {
  if (side === undefined) return undefined;
  const { style, color }: Partial<BorderLine> = typeof side === 'string' ? { style: side } : side;
  if (!style || !BORDER_STYLES.includes(style)) {
    throw invalidInput(
      `Invalid border style "${style ?? JSON.stringify(side)}": use ${BORDER_STYLES.join(', ')}`
    );
  }
  return `${BORDER_LINES[style]} ${color === undefined ? '#000000' : hexColor(color)}`;
};

const isPerSide = (border: BorderSide | BorderSides): border is BorderSides =>
  typeof border === 'object' && border.style === undefined && border.color === undefined;

const bordersXml = (border: CellStyle['border']): string[] => {
  if (!border) return [];
  const whole = border === true ? 'thin' : border;
  const sides: BorderSides = isPerSide(whole)
    ? whole
    : { left: whole, right: whole, top: whole, bottom: whole };
  const { diagonal, diagonalUp, diagonalDown } = sides;
  if (!diagonal !== !(diagonalUp || diagonalDown)) {
    throw invalidInput(
      'A diagonal border needs both a diagonal line and diagonalUp or diagonalDown'
    );
  }
  const attributes: string[] = [];
  for (const side of BORDER_SIDES) {
    const value = borderValue(sides[side]);
    if (value) attributes.push(`fo:border-${side}="${value}"`);
  }
  const diagonalLine = borderValue(diagonal);
  if (diagonalLine && diagonalUp) attributes.push(`style:diagonal-bl-tr="${diagonalLine}"`);
  if (diagonalLine && diagonalDown) attributes.push(`style:diagonal-tl-br="${diagonalLine}"`);
  return attributes;
};

const checkFontSize = (size: unknown): number => {
  if (typeof size !== 'number' || !Number.isFinite(size) || size < 1 || size > 409) {
    throw invalidInput(`Font size ${String(size)} must be a number from 1 to 409`);
  }
  return size;
};

const rotationXml = (degrees: number): string => {
  if (degrees === VERTICAL_TEXT) return 'style:direction="ttb"';
  if (!Number.isInteger(degrees) || degrees < -90 || degrees > 90) {
    throw invalidInput(
      `Text rotation ${degrees} must be a whole number from -90 to 90, or 255 for vertical text`
    );
  }
  return `style:rotation-angle="${degrees < 0 ? 360 + degrees : degrees}"`;
};

const elementXml = (name: string, attributes: string[]): string =>
  attributes.length > 0 ? `<${name} ${attributes.join(' ')}/>` : '';

const wallClock = (date: Date): number =>
  Date.UTC(
    date.getFullYear(),
    date.getMonth(),
    date.getDate(),
    date.getHours(),
    date.getMinutes(),
    date.getSeconds(),
    date.getMilliseconds()
  );

const timeOfDay = (date: Date): number | undefined => {
  const clock = wallClock(date);
  return clock >= TIME_ZERO && clock < FIRST_DATE ? clock - TIME_ZERO : undefined;
};

const durationOf = (milliseconds: number): string => {
  const seconds = Math.floor(milliseconds / 1000) % 60;
  const fraction = milliseconds % 1000;
  return `PT${Math.floor(milliseconds / 3_600_000)}H${String(Math.floor(milliseconds / 60_000) % 60).padStart(2, '0')}M${String(seconds).padStart(2, '0')}${fraction ? `.${String(fraction).padStart(3, '0')}` : ''}S`;
};

const isoDate = (date: Date): string => {
  const year = date.getFullYear();
  if (year < 0 || year > 9999) {
    throw invalidInput(`Date ${date.toISOString()} is outside the years 0 to 9999`);
  }
  const pad = (value: number, length = 2) => String(value).padStart(length, '0');
  const milliseconds = date.getMilliseconds();
  return `${pad(year, 4)}-${pad(date.getMonth() + 1)}-${pad(date.getDate())}T${pad(date.getHours())}:${pad(date.getMinutes())}:${pad(date.getSeconds())}${milliseconds ? `.${pad(milliseconds, 3)}` : ''}`;
};

const SPACE_RUN = / {2,}|^ | $/g;

const paragraphsXml = (text: string): string =>
  text
    .split(/\r\n|\r|\n/)
    .map(
      line =>
        `<text:p>${escapeXml(line)
          .replace(SPACE_RUN, run =>
            run.length === 1 ? '<text:s/>' : `<text:s text:c="${run.length}"/>`
          )
          .replace(/\t/g, '<text:tab/>')}</text:p>`
    )
    .join('');

class OdsStyles {
  readonly fonts = new Set<string>([DEFAULT_FONT]);
  private readonly cells = new Map<string, string>();
  private readonly dataStyles = new Map<string, string | undefined>();
  private readonly columns = new Map<string, string>();
  private readonly rows = new Map<string, string>();
  private readonly automatic: string[] = [];
  private readonly numberStyles: string[] = [];
  private readonly cellXml: string[] = [];
  private booleanStyle?: string;

  tableStyle(hidden: boolean): string {
    return hidden ? 'ta2' : 'ta1';
  }

  private dataStyleName(code: string): string | undefined {
    if (!this.dataStyles.has(code)) {
      const name = `N${this.numberStyles.length + 1}`;
      const xml = formatToDataStyle(code, name);
      if (xml) this.numberStyles.push(xml);
      this.dataStyles.set(code, xml ? name : undefined);
    }
    return this.dataStyles.get(code);
  }

  private booleanDataStyle(): string {
    if (!this.booleanStyle) {
      this.booleanStyle = `N${this.numberStyles.length + 1}`;
      this.numberStyles.push(
        `<number:boolean-style style:name="${this.booleanStyle}"><number:boolean/></number:boolean-style>`
      );
    }
    return this.booleanStyle;
  }

  cellStyle(style: CellStyle | undefined, value: unknown): string | undefined {
    const format = style?.numberFormat;
    const dataStyle = isDate(value)
      ? this.dataStyleName(
          format && isDateFormatCode(format)
            ? format
            : timeOfDay(value) === undefined
              ? DEFAULT_DATE_FORMAT
              : DEFAULT_TIME_FORMAT
        )
      : format !== undefined && format !== ''
        ? this.dataStyleName(String(format))
        : typeof value === 'boolean'
          ? this.booleanDataStyle()
          : undefined;
    const properties = style ? this.propertiesXml(style) : '';
    if (!properties && !dataStyle) return undefined;
    const key = `${dataStyle ?? ''}\u0000${properties}`;
    let name = this.cells.get(key);
    if (!name) {
      name = `ce${this.cells.size + 1}`;
      this.cells.set(key, name);
      this.cellXml.push(
        `<style:style style:name="${name}" style:family="table-cell" style:parent-style-name="Default"${dataStyle ? ` style:data-style-name="${dataStyle}"` : ''}>${properties}</style:style>`
      );
    }
    return name;
  }

  private propertiesXml(style: CellStyle): string {
    const cell: string[] = [];
    const paragraph: string[] = [];
    const text: string[] = [];
    if (style.background !== undefined) {
      cell.push(`fo:background-color="${hexColor(style.background)}"`);
    }
    cell.push(...bordersXml(style.border));
    if (style.wrapText) cell.push('fo:wrap-option="wrap"');
    if (style.verticalAlign !== undefined) {
      if (!VERTICAL_ALIGNMENTS.includes(style.verticalAlign)) {
        throw invalidInput(
          `Vertical alignment "${style.verticalAlign}" must be top, middle or bottom`
        );
      }
      cell.push(`style:vertical-align="${style.verticalAlign}"`);
    }
    if (style.textRotation) cell.push(rotationXml(style.textRotation));
    if (style.shrinkToFit) cell.push('style:shrink-to-fit="true"');
    if (style.align !== undefined) {
      const align = ALIGNMENTS[style.align];
      if (!align) throw invalidInput(`Alignment "${style.align}" must be left, center or right`);
      cell.push('style:text-align-source="fix"');
      paragraph.push(`fo:text-align="${align}"`);
    }
    if (style.bold) text.push('fo:font-weight="bold"');
    if (style.italic) text.push('fo:font-style="italic"');
    if (style.underline) {
      text.push(
        'style:text-underline-style="solid" style:text-underline-width="auto" style:text-underline-color="font-color"'
      );
    }
    if (style.strike) {
      text.push('style:text-line-through-style="solid" style:text-line-through-type="single"');
    }
    if (style.color !== undefined) text.push(`fo:color="${hexColor(style.color)}"`);
    if (style.fontSize) text.push(`fo:font-size="${checkFontSize(style.fontSize)}pt"`);
    if (style.fontName) {
      this.fonts.add(style.fontName);
      text.push(`style:font-name="${escapeXmlAttr(style.fontName)}"`);
    }
    return (
      elementXml('style:table-cell-properties', cell) +
      elementXml('style:paragraph-properties', paragraph) +
      elementXml('style:text-properties', text)
    );
  }

  columnStyle(width: number | undefined): string | undefined {
    if (width === undefined) return undefined;
    const inches = `${roundTo((width * POINTS_PER_WIDTH_UNIT) / 72, 4)}in`;
    let name = this.columns.get(inches);
    if (!name) {
      name = `co${this.columns.size + 1}`;
      this.columns.set(inches, name);
      this.automatic.push(
        `<style:style style:name="${name}" style:family="table-column"><style:table-column-properties fo:break-before="auto" style:column-width="${inches}"/></style:style>`
      );
    }
    return name;
  }

  rowStyle(height: number | undefined): string | undefined {
    if (height === undefined) return undefined;
    const points = `${roundTo(height, 3)}pt`;
    let name = this.rows.get(points);
    if (!name) {
      name = `ro${this.rows.size + 1}`;
      this.rows.set(points, name);
      this.automatic.push(
        `<style:style style:name="${name}" style:family="table-row"><style:table-row-properties style:row-height="${points}" style:use-optimal-row-height="false" fo:break-before="auto"/></style:style>`
      );
    }
    return name;
  }

  fontDeclarations(fonts: Iterable<string>): string {
    return `<office:font-face-decls>${[...fonts]
      .map(
        font =>
          `<style:font-face style:name="${escapeXmlAttr(font)}" svg:font-family="${escapeXmlAttr(/\s/.test(font) ? `'${font}'` : font)}"/>`
      )
      .join('')}</office:font-face-decls>`;
  }

  automaticStylesXml(): string {
    const tables = [true, false]
      .map(
        visible =>
          `<style:style style:name="${this.tableStyle(!visible)}" style:family="table" style:master-page-name="${MASTER_PAGE}"><style:table-properties table:display="${visible}" style:writing-mode="lr-tb"/></style:style>`
      )
      .join('');
    return `<office:automatic-styles>${tables}${this.automatic.join('')}${this.numberStyles.join('')}${this.cellXml.join('')}</office:automatic-styles>`;
  }
}

interface Merge {
  range: CellRange;
}

const overlaps = (a: CellRange, b: CellRange): boolean =>
  a.start.row <= b.end.row &&
  b.start.row <= a.end.row &&
  a.start.col <= b.end.col &&
  b.start.col <= a.end.col;

const prepareMerges = (ranges: string[] = []): Merge[] => {
  const merges: Merge[] = [];
  for (const text of ranges) {
    const range = parseRange(text);
    const other = merges.find(merge => overlaps(merge.range, range));
    if (other) {
      throw invalidInput(
        `Merged ranges ${indexToCoordinate(other.range.start.row, other.range.start.col)} and ${text} overlap`
      );
    }
    merges.push({ range });
  }
  return merges;
};

const notesByCell = (sheet: ExcelData): Map<string, Note> => {
  const notes = new Map<string, Note>();
  for (const item of sheet.notes ?? []) {
    const note = (item as { note?: Note } | undefined)?.note;
    if (!note || typeof note.cell !== 'string')
      throw invalidInput('Create each entry of notes with note()');
    const { start } = parseRange(note.cell);
    const key = `${start.row}-${start.col}`;
    if (notes.has(key)) throw invalidInput(`Two notes on cell ${note.cell}`);
    notes.set(key, note);
  }
  return notes;
};

const annotationXml = (note: Note | undefined): string =>
  note
    ? `<office:annotation${note.visible ? ' office:display="true"' : ''}>${note.author ? `<dc:creator>${escapeXml(note.author)}</dc:creator>` : ''}${paragraphsXml(note.text)}</office:annotation>`
    : '';

const valueXml = (value: unknown, formula: string | undefined, ref: string, percent: boolean) => {
  if (value === null || value === undefined) return { attributes: '', text: '' };
  if (value instanceof Date) {
    if (!isDate(value)) throw invalidInput(`Cell ${ref} holds an invalid Date`);
    const time = timeOfDay(value);
    if (time !== undefined) {
      const hours = Math.floor(time / 3_600_000);
      const minutes = String(Math.floor(time / 60_000) % 60).padStart(2, '0');
      return {
        attributes: ` office:value-type="time" office:time-value="${durationOf(time)}"`,
        text: `${hours}:${minutes}`,
      };
    }
    const iso = isoDate(value);
    return { attributes: ` office:value-type="date" office:date-value="${iso}"`, text: iso };
  }
  if (typeof value === 'number') {
    if (!Number.isFinite(value)) {
      throw invalidInput(`Cell ${ref} holds ${value}, which a worksheet cannot store`);
    }
    return {
      attributes: ` office:value-type="${percent ? 'percentage' : 'float'}" office:value="${value}"`,
      text: String(value),
    };
  }
  if (typeof value === 'boolean') {
    return {
      attributes: ` office:value-type="boolean" office:boolean-value="${value}"`,
      text: value ? 'TRUE' : 'FALSE',
    };
  }
  if (typeof value === 'object') {
    if ('error' in value) {
      const error = (value as { error: unknown }).error;
      if (!isExcelErrorValue(error)) {
        throw invalidInput(`Cell ${ref} holds ${String(error)}, which a worksheet cannot store`);
      }
      return {
        formula: formula === undefined ? `of:=${error}` : undefined,
        attributes: ' office:value-type="string" office:string-value="" calcext:value-type="error"',
        text: error,
      };
    }
    if (isRichText(value) && formula === undefined) {
      const runs = value.richText;
      if (!Array.isArray(runs) || runs.length === 0) {
        throw invalidInput(`Cell ${ref} needs at least one richText run`);
      }
      const text = runs
        .map(run => {
          if (typeof run?.text !== 'string') {
            throw invalidInput(`Each richText run in cell ${ref} needs text`);
          }
          return run.text;
        })
        .join('');
      validateCellValue(text);
      return { attributes: ' office:value-type="string"', text };
    }
    throw invalidInput(`Cell ${ref} needs a string formula or text`);
  }
  const text = String(value);
  validateCellValue(text);
  return {
    attributes: ` office:value-type="string"${formula === undefined ? '' : ` office:string-value="${escapeXmlAttr(text)}"`}`,
    text,
  };
};

const hasPercent = (format: string | undefined): boolean =>
  format !== undefined && /%/.test(format.replace(/"[^"]*"|\\./g, ''));

interface CellContext {
  element: string;
  row: number;
  column: number;
  style?: CellStyle;
  spans?: CellRange;
  note?: Note;
}

const cellXml = (cell: CellValue, context: CellContext, styles: OdsStyles): string => {
  const ref = indexToCoordinate(context.row, context.column);
  const { formula, value } = splitCell(cell);
  if (formula === '') throw invalidInput(`Cell ${ref} needs a formula`);
  const content = valueXml(value, formula, ref, hasPercent(context.style?.numberFormat));
  const styleName = styles.cellStyle(context.style, value);
  const formulaText =
    content.formula ?? (formula === undefined ? undefined : excelToOpenFormula(formula));
  const spans = context.spans
    ? ` table:number-columns-spanned="${context.spans.end.col - context.spans.start.col + 1}" table:number-rows-spanned="${context.spans.end.row - context.spans.start.row + 1}"`
    : '';
  const attributes = `${styleName ? ` table:style-name="${styleName}"` : ''}${spans}${formulaText ? ` table:formula="${escapeXmlAttr(formulaText)}"` : ''}${content.attributes}`;
  const body =
    annotationXml(context.note) +
    (content.text === '' && value !== '' ? '' : paragraphsXml(content.text));
  return body
    ? `<${context.element}${attributes}>${body}</${context.element}>`
    : `<${context.element}${attributes}/>`;
};

const repeated = (xml: string, count: number, attribute: string): string =>
  count === 1 ? xml : xml.replace(/^<([\w:-]+)/, `<$1 ${attribute}="${count}"`);

const runsXml = (items: string[], attribute: string): string => {
  let xml = '';
  for (let index = 0; index < items.length;) {
    let end = index + 1;
    const groups = !items[index].includes('-spanned=');
    while (groups && end < items.length && items[end] === items[index]) end++;
    xml += repeated(items[index], end - index, attribute);
    index = end;
  }
  return xml;
};

const checkIndexes = (
  indexes: number[] | undefined,
  check: (index: number) => void
): Set<number> => {
  const set = new Set<number>();
  for (const index of indexes ?? []) {
    check(index);
    set.add(index);
  }
  return set;
};

const tableXml = (
  sheet: ExcelData,
  name: string,
  hidden: boolean,
  styles: OdsStyles
): { xml: string; freeze?: { row: number; col: number } } => {
  if (!sheet || !Array.isArray(sheet.data))
    throw invalidInput(`Sheet "${name}" needs a data array`);
  const options = sheet.options ?? {};
  const data = sheet.data;
  const cellStyles = sheet.styles ?? {};
  const merges = prepareMerges(sheet.mergeCells);
  const notes = notesByCell(sheet);
  const widths = options.columnWidths ?? (options.autoWidth ? calculateColumnWidths(data) : []);
  widths.forEach((width, index) => {
    if (width === undefined || width === null) return;
    if (typeof width !== 'number' || !Number.isFinite(width) || width < 0 || width > 255) {
      throw invalidInput(`Column ${index + 1} width ${String(width)} must be from 0 to 255`);
    }
  });
  const hiddenColumns = checkIndexes(options.hiddenColumns, validateColIndex);
  const hiddenRows = checkIndexes(options.hiddenRows, validateRowIndex);
  const heights = options.rowHeights ?? {};
  for (const row of rowIndexes(heights)) {
    validateRowIndex(row);
    if (!isRowHeight(heights[row])) {
      throw invalidInput(
        `Row ${row + 1} height ${heights[row]} must be above 0 and at most ${MAX_ROW_HEIGHT} points`
      );
    }
  }

  const coverage = new Map<number, Merge[]>();
  let width = 0;
  for (const merge of merges) {
    for (let row = merge.range.start.row; row <= merge.range.end.row; row++) {
      const list = coverage.get(row) ?? [];
      list.push(merge);
      coverage.set(row, list);
    }
    width = Math.max(width, merge.range.end.col + 1);
  }
  const noteWidths = new Map<number, number>();
  for (const key of notes.keys()) {
    const [row, column] = key.split('-').map(Number);
    noteWidths.set(row, Math.max(noteWidths.get(row) ?? 0, column + 1));
  }
  const rows = new Set<number>([
    ...rowIndexes(data),
    ...rowIndexes(heights),
    ...hiddenRows,
    ...coverage.keys(),
    ...noteWidths.keys(),
  ]);

  const rowXml = (row: number): string => {
    validateRowIndex(row);
    const values = data[row] ?? [];
    const rowMerges = coverage.get(row) ?? [];
    let rowWidth = Math.max(values.length, noteWidths.get(row) ?? 0);
    for (const merge of rowMerges) rowWidth = Math.max(rowWidth, merge.range.end.col + 1);
    width = Math.max(width, rowWidth);
    const cells: string[] = [];
    for (let column = 0; column < rowWidth; column++) {
      validateColIndex(column);
      const merge = rowMerges.find(
        candidate => column >= candidate.range.start.col && column <= candidate.range.end.col
      );
      const anchor = merge && merge.range.start.row === row && merge.range.start.col === column;
      cells.push(
        cellXml(
          values[column],
          {
            element: merge && !anchor ? 'table:covered-table-cell' : 'table:table-cell',
            row,
            column,
            style: cellStyles[`${row}-${column}`],
            spans: anchor ? merge.range : undefined,
            note: notes.get(`${row}-${column}`),
          },
          styles
        )
      );
    }
    const rowStyle = styles.rowStyle(heights[row]);
    const attributes = `${rowStyle ? ` table:style-name="${rowStyle}"` : ''}${hiddenRows.has(row) ? ' table:visibility="collapse"' : ''}`;
    return `<table:table-row${attributes}>${cells.length > 0 ? runsXml(cells, 'table:number-columns-repeated') : '<table:table-cell/>'}</table:table-row>`;
  };

  const rowItems: string[] = [];
  let rowsXml = '';
  let next = 0;
  for (const row of [...rows].sort((a, b) => a - b)) {
    if (row > next) {
      rowsXml += runsXml(rowItems.splice(0), 'table:number-rows-repeated');
      rowsXml += repeated(
        '<table:table-row><table:table-cell/></table:table-row>',
        row - next,
        'table:number-rows-repeated'
      );
    }
    rowItems.push(rowXml(row));
    next = row + 1;
  }
  rowsXml += runsXml(rowItems, 'table:number-rows-repeated');
  if (!rowsXml) rowsXml = '<table:table-row><table:table-cell/></table:table-row>';

  const columnCount = Math.max(
    width,
    widths.length,
    hiddenColumns.size > 0 ? Math.max(...hiddenColumns) + 1 : 0,
    1
  );
  const columns: string[] = [];
  for (let column = 0; column < columnCount; column++) {
    const style = styles.columnStyle(widths[column] ?? undefined);
    columns.push(
      `<table:table-column${style ? ` table:style-name="${style}"` : ''}${hiddenColumns.has(column) ? ' table:visibility="collapse"' : ''}/>`
    );
  }

  const freeze = options.freezePane;
  let frozen: { row: number; col: number } | undefined;
  if (freeze) {
    const { row = 0, col = 0 } = freeze;
    validateRowIndex(row);
    validateColIndex(col);
    if (row > 0 || col > 0) frozen = { row, col };
  }

  return {
    xml: `<table:table table:name="${escapeXmlAttr(name)}" table:style-name="${styles.tableStyle(hidden)}">${runsXml(columns, 'table:number-columns-repeated')}${rowsXml}</table:table>`,
    freeze: frozen,
  };
};

const settingsXml = (
  names: string[],
  frozen: Array<{ row: number; col: number } | undefined>,
  activeTable: string
): string => {
  const item = (name: string, type: string, value: string | number) =>
    `<config:config-item config:name="${name}" config:type="${type}">${value}</config:config-item>`;
  const tables = names
    .map((name, index) => {
      const pane = frozen[index] ?? { row: 0, col: 0 };
      return `<config:config-item-map-entry config:name="${escapeXmlAttr(name)}">${item('HorizontalSplitMode', 'short', pane.col > 0 ? 2 : 0)}${item('VerticalSplitMode', 'short', pane.row > 0 ? 2 : 0)}${item('HorizontalSplitPosition', 'int', pane.col)}${item('VerticalSplitPosition', 'int', pane.row)}${item('ActiveSplitRange', 'short', 2)}${item('PositionLeft', 'int', 0)}${item('PositionRight', 'int', pane.col)}${item('PositionTop', 'int', 0)}${item('PositionBottom', 'int', pane.row)}</config:config-item-map-entry>`;
    })
    .join('');
  return `${XML_DECLARATION}<office:document-settings${namespaces('office', 'config')} office:version="1.2"><office:settings><config:config-item-set config:name="ooo:view-settings"><config:config-item-map-indexed config:name="Views"><config:config-item-map-entry>${item('ViewId', 'string', 'view1')}<config:config-item-map-named config:name="Tables">${tables}</config:config-item-map-named>${item('ActiveTable', 'string', escapeXml(activeTable))}</config:config-item-map-entry></config:config-item-map-indexed></config:config-item-set></office:settings></office:document-settings>`;
};

const metaXml = ({ creator = 'Excel Bridge', title, subject }: OdsWriterOptions): string => {
  const now = new Date().toISOString();
  const field = (name: string, value: string | undefined) =>
    value ? `<${name}>${escapeXml(value)}</${name}>` : '';
  return `${XML_DECLARATION}<office:document-meta${namespaces('office', 'meta', 'dc')} office:version="1.2"><office:meta><meta:generator>Excel Bridge</meta:generator>${field('meta:initial-creator', creator)}${field('dc:creator', creator)}<meta:creation-date>${now}</meta:creation-date><dc:date>${now}</dc:date>${field('dc:title', title)}${field('dc:subject', subject)}</office:meta></office:document-meta>`;
};

const manifestXml = () =>
  `${XML_DECLARATION}<manifest:manifest${namespaces('manifest')} manifest:version="1.2"><manifest:file-entry manifest:full-path="/" manifest:version="1.2" manifest:media-type="${ODS_CONTENT_TYPE}"/>${[
    'content.xml',
    'styles.xml',
    'meta.xml',
    'settings.xml',
  ]
    .map(
      path => `<manifest:file-entry manifest:full-path="${path}" manifest:media-type="text/xml"/>`
    )
    .join('')}</manifest:manifest>`;

const packageFiles = (sheets: ExcelData[], options: OdsWriterOptions): ZipFiles => {
  if (!Array.isArray(sheets)) throw invalidInput('Expected an array of sheets');
  const names = sheets.map((sheet, index) => sheet?.options?.name || `Sheet${index + 1}`);
  validateSheetNames(names);
  const hidden = sheets.map(sheet => (sheet?.options?.state ?? 'visible') !== 'visible');
  const activeIndex = hidden.indexOf(false);
  if (activeIndex < 0) throw invalidInput('At least one sheet must be visible');
  const styles = new OdsStyles();
  const tables = sheets.map((sheet, index) => tableXml(sheet, names[index], hidden[index], styles));
  const content = `${XML_DECLARATION}<office:document-content${namespaces('office', 'style', 'text', 'table', 'fo', 'number', 'svg', 'dc', 'of', 'calcext', 'loext')} office:version="1.2">${styles.fontDeclarations(styles.fonts)}${styles.automaticStylesXml()}<office:body><office:spreadsheet><table:calculation-settings table:automatic-find-labels="false" table:use-regular-expressions="false" table:use-wildcards="true"/>${tables.map(table => table.xml).join('')}</office:spreadsheet></office:body></office:document-content>`;
  const stylesXml = `${XML_DECLARATION}<office:document-styles${namespaces('office', 'style', 'fo', 'svg', 'table', 'number')} office:version="1.2">${styles.fontDeclarations([DEFAULT_FONT])}<office:styles><style:default-style style:family="table-cell"><style:text-properties style:font-name="${DEFAULT_FONT}" fo:font-size="11pt"/></style:default-style><style:style style:name="Default" style:family="table-cell"/></office:styles><office:automatic-styles><style:page-layout style:name="pm1"/></office:automatic-styles><office:master-styles><style:master-page style:name="${MASTER_PAGE}" style:page-layout-name="pm1"/></office:master-styles></office:document-styles>`;
  return {
    mimetype: { stored: encodeUtf8(ODS_CONTENT_TYPE) },
    'META-INF/manifest.xml': encodeUtf8(manifestXml()),
    'content.xml': encodeUtf8(content),
    'styles.xml': encodeUtf8(stylesXml),
    'meta.xml': encodeUtf8(metaXml(options ?? {})),
    'settings.xml': encodeUtf8(
      settingsXml(
        names,
        tables.map(table => table.freeze),
        names[activeIndex]
      )
    ),
  };
};

export const createOdsBuffer = (sheets: ExcelData[], options: OdsWriterOptions = {}): Uint8Array =>
  zip(packageFiles(sheets, options));

export const createOds = (sheets: ExcelData[], options?: OdsWriterOptions): Blob => {
  if (typeof Blob === 'undefined') {
    throw new ExcelBridgeError(
      'UNSUPPORTED',
      'Blob is not available in this environment. Use createOdsBuffer() for Node.js.'
    );
  }
  return new Blob([createOdsBuffer(sheets, options) as BlobPart], { type: ODS_CONTENT_TYPE });
};
