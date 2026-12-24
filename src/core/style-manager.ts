import { escapeXmlAttr } from './xml-escape';
import { invalidInput } from './errors';
import { BORDER_SIDES, BORDER_STYLES } from './borders';
import type { BorderLine, BorderSide, BorderSides } from './borders';
import { isDateFormatCode } from './date-utils';
import { checkNumber } from './sheet-setup';
import { CellStyle, ConditionalFormatStyle } from './types';

export function normalizeColor(color: string): string {
  const match = /^#?([0-9a-f]{3}|[0-9a-f]{6}|[0-9a-f]{8})$/i.exec(color);
  if (!match) {
    throw invalidInput(`Invalid colour "${color}": use #RGB, #RRGGBB or #AARRGGBB`);
  }
  let normalized = match[1];

  if (normalized.length === 3) {
    normalized = normalized
      .split('')
      .map(c => c + c)
      .join('');
  }

  if (normalized.length === 6) {
    normalized = 'FF' + normalized;
  }

  return normalized.toUpperCase();
}

type Table = Map<string, number>;

const FIRST_CUSTOM_NUM_FMT_ID = 164;
const BUILT_IN_DATE_NUM_FMT_ID = 14;

type ApplyFlags = Partial<
  Record<
    | 'applyFont'
    | 'applyFill'
    | 'applyBorder'
    | 'applyNumberFormat'
    | 'applyAlignment'
    | 'applyProtection',
    unknown
  >
>;

const KEYED_STYLE_FIELDS: Record<keyof CellStyle, true> = {
  background: true,
  border: true,
  bold: true,
  italic: true,
  underline: true,
  strike: true,
  color: true,
  fontSize: true,
  fontName: true,
  align: true,
  verticalAlign: true,
  wrapText: true,
  textRotation: true,
  indent: true,
  shrinkToFit: true,
  numberFormat: true,
  locked: true,
  hidden: true,
};

let styleFields: (keyof CellStyle)[] | undefined;

const intern = (table: Table, xml: string): number => {
  let id = table.get(xml);
  if (id === undefined) {
    id = table.size;
    table.set(xml, id);
  }
  return id;
};

const joinEntries = (table: Table): string => Array.from(table.keys()).join('\n');

const indentedLines = (...lines: unknown[]): string =>
  lines
    .filter(Boolean)
    .map(line => `\n      ${line}`)
    .join('');

const fontXml = ({
  bold,
  italic,
  strike,
  underline,
  color,
  fontSize,
  fontName,
}: CellStyle): string =>
  '    <font>' +
  indentedLines(
    bold && '<b/>',
    italic && '<i/>',
    strike && '<strike/>',
    underline && '<u/>',
    `<sz val="${fontSize || 11}"/>`,
    color && `<color rgb="${normalizeColor(color)}"/>`,
    `<name val="${escapeXmlAttr(fontName || 'Calibri')}"/>`
  ) +
  '\n    </font>';

const fillXml = (background?: string): string =>
  `    <fill>\n      <patternFill patternType="${background ? 'solid' : 'none'}"${
    background
      ? `>\n        <fgColor rgb="${normalizeColor(background)}"/>\n      </patternFill>`
      : '/>'
  }\n    </fill>`;

const OPAQUE_BLACK = 'FF000000';

const borderSideXml = (side: string, spec?: BorderSide): string => {
  if (!spec) return `<${side}/>`;
  const { style, color }: Partial<BorderLine> = typeof spec === 'string' ? { style: spec } : spec;
  if (!style || !BORDER_STYLES.includes(style)) {
    throw invalidInput(
      `Invalid border style "${style ?? JSON.stringify(spec)}": use ${BORDER_STYLES.join(', ')}`
    );
  }
  return `<${side} style="${style}"><color rgb="${color ? normalizeColor(color) : OPAQUE_BLACK}"/></${side}>`;
};

const isPerSide = (border: BorderSide | BorderSides): border is BorderSides =>
  typeof border === 'object' && border.style === undefined && border.color === undefined;

const borderXml = (border: CellStyle['border'] = false): string => {
  const whole = border === true ? 'thin' : border;
  const sides: BorderSides = !whole
    ? {}
    : isPerSide(whole)
      ? whole
      : { left: whole, right: whole, top: whole, bottom: whole };
  const { diagonal, diagonalUp, diagonalDown } = sides;
  if (!diagonal !== !(diagonalUp || diagonalDown)) {
    throw invalidInput(
      'A diagonal border needs both a diagonal line and diagonalUp or diagonalDown'
    );
  }
  return (
    `    <border${diagonalUp ? ' diagonalUp="1"' : ''}${diagonalDown ? ' diagonalDown="1"' : ''}>` +
    BORDER_SIDES.map(side => borderSideXml(side, sides[side])).join('') +
    `\n      ${borderSideXml('diagonal', diagonal)}\n    </border>`
  );
};

const VERTICAL_TEXT = 255;

export const rotationCode = (degrees: number): number => {
  if (degrees === VERTICAL_TEXT) return degrees;
  if (!Number.isInteger(degrees) || degrees < -90 || degrees > 90) {
    throw invalidInput(
      `Text rotation ${degrees} must be a whole number from -90 to 90, or 255 for vertical text`
    );
  }
  return degrees < 0 ? 90 - degrees : degrees;
};

const alignmentXml = ({
  align,
  verticalAlign,
  wrapText,
  textRotation,
  indent,
  shrinkToFit,
}: CellStyle): string => {
  const attributes =
    (align ? ` horizontal="${escapeXmlAttr(align)}"` : '') +
    (verticalAlign
      ? ` vertical="${escapeXmlAttr(verticalAlign === 'middle' ? 'center' : verticalAlign)}"`
      : '') +
    (textRotation ? ` textRotation="${rotationCode(textRotation)}"` : '') +
    (wrapText ? ' wrapText="1"' : '') +
    (indent ? ` indent="${checkNumber('Indent', indent, 0, 250)}"` : '') +
    (shrinkToFit ? ' shrinkToFit="1"' : '');
  return attributes && `<alignment${attributes}/>`;
};

const protectionXml = ({ locked, hidden }: CellStyle): string =>
  locked === false || hidden
    ? `<protection${locked === false ? ' locked="0"' : ''}${hidden ? ' hidden="1"' : ''}/>`
    : '';

const dxfXml = ({ bold, italic, color, background }: ConditionalFormatStyle): string => {
  const font =
    bold || italic || color
      ? `<font>${bold ? '<b/>' : ''}${italic ? '<i/>' : ''}${color ? `<color rgb="${normalizeColor(color)}"/>` : ''}</font>`
      : '';
  const fill = background
    ? `<fill><patternFill><bgColor rgb="${normalizeColor(background)}"/></patternFill></fill>`
    : '';
  return `    <dxf>${font}${fill}</dxf>`;
};

const styleKey = (style: CellStyle): string =>
  JSON.stringify(
    (styleFields ??= Object.keys(KEYED_STYLE_FIELDS) as (keyof CellStyle)[]).map(
      field => style[field]
    )
  );

export class StyleManager {
  private fonts: Table = new Map();
  private fills: Table = new Map();
  private borders: Table = new Map();
  private numFmts: Table = new Map();
  private dxfs: Table = new Map();
  private cellXfs: Table = new Map();
  private styleIds: Map<string, number> = new Map();
  private idsByStyleObject: WeakMap<CellStyle, number> = new WeakMap();

  constructor(private readonly reuseIdsForSameObject = false) {
    intern(this.fonts, fontXml({}));
    intern(this.fills, fillXml());
    intern(this.fills, '    <fill>\n      <patternFill patternType="gray125"/>\n    </fill>');
    intern(this.borders, borderXml());
    this.internXf(0, 0, 0, 0);
  }

  getStyleId(style: CellStyle): number {
    const cacheable = this.reuseIdsForSameObject && typeof style === 'object' && style !== null;
    const known = cacheable ? this.idsByStyleObject.get(style) : undefined;
    if (known !== undefined) return known;
    const key = styleKey(style);
    let id = this.styleIds.get(key);
    if (id === undefined) {
      id = this.registerStyle(style);
      this.styleIds.set(key, id);
    }
    if (cacheable) this.idsByStyleObject.set(style, id);
    return id;
  }

  getDateStyleId(style?: CellStyle): number {
    const key = style ? `date${styleKey(style)}` : 'date';
    let id = this.styleIds.get(key);
    if (id === undefined) {
      id = this.registerStyle(style ?? {}, BUILT_IN_DATE_NUM_FMT_ID);
      this.styleIds.set(key, id);
    }
    return id;
  }

  private registerStyle(style: CellStyle, defaultNumFmtId = 0): number {
    const { background, bold, italic, underline, strike, color, fontSize, fontName } = style;
    const numberFormat =
      defaultNumFmtId && style.numberFormat && !isDateFormatCode(style.numberFormat)
        ? undefined
        : style.numberFormat;
    const alignment = alignmentXml(style);
    const protection = protectionXml(style);
    const fontId = intern(this.fonts, fontXml(style));
    const fillId = intern(this.fills, fillXml(background));
    const borderId = intern(this.borders, borderXml(style.border));
    const numFmtId = numberFormat ? this.getNumFmtId(numberFormat) : defaultNumFmtId;
    return this.internXf(
      fontId,
      fillId,
      borderId,
      numFmtId,
      {
        applyFont: bold || italic || underline || strike || color || fontSize || fontName,
        applyFill: background,
        applyBorder: borderId,
        applyNumberFormat: numFmtId,
        applyAlignment: alignment,
        applyProtection: protection,
      },
      [alignment, protection]
    );
  }

  getNumFmtId(code: string): number {
    return FIRST_CUSTOM_NUM_FMT_ID + intern(this.numFmts, code);
  }

  private internXf(
    fontId: number,
    fillId: number,
    borderId: number,
    numFmtId: number,
    applied: ApplyFlags = {},
    children: string[] = []
  ): number {
    const flags = Object.entries(applied)
      .filter(([, enabled]) => enabled)
      .map(([flag]) => ` ${flag}="1"`)
      .join('');
    const open = `    <xf numFmtId="${numFmtId}" fontId="${fontId}" fillId="${fillId}" borderId="${borderId}" xfId="0"${flags}`;
    const body = indentedLines(...children);
    return intern(this.cellXfs, body ? `${open}>${body}\n    </xf>` : `${open}/>`);
  }

  generateFontsXml(): string {
    return joinEntries(this.fonts);
  }

  generateFillsXml(): string {
    return joinEntries(this.fills);
  }

  generateBordersXml(): string {
    return joinEntries(this.borders);
  }

  generateCellXfsXml(): string {
    return joinEntries(this.cellXfs);
  }

  generateNumFmtsXml(): string {
    return Array.from(
      this.numFmts.keys(),
      (code, index) =>
        `    <numFmt numFmtId="${FIRST_CUSTOM_NUM_FMT_ID + index}" formatCode="${escapeXmlAttr(code)}"/>`
    ).join('\n');
  }

  getNumFmtsCount(): number {
    return this.numFmts.size;
  }

  getDxfId(style: ConditionalFormatStyle): number {
    return this.addDxf(dxfXml(style));
  }

  addDxf(xml: string): number {
    return intern(this.dxfs, xml);
  }

  generateDxfsXml(): string {
    return joinEntries(this.dxfs);
  }

  getDxfsCount(): number {
    return this.dxfs.size;
  }

  getFontsCount(): number {
    return this.fonts.size;
  }

  getFillsCount(): number {
    return this.fills.size;
  }

  getBordersCount(): number {
    return this.borders.size;
  }

  getCellXfsCount(): number {
    return this.cellXfs.size;
  }
}
