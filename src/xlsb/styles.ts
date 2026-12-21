import { invalidInput } from '../core/errors';
import { BORDER_SIDES, BORDER_STYLES } from '../core/borders';
import type { BorderLine, BorderSide, BorderSides } from '../core/borders';
import { isDateFormatCode } from '../core/date-utils';
import { checkNumber } from '../core/sheet-setup';
import { normalizeColor, rotationCode } from '../core/style-manager';
import type { CellStyle } from '../core/types';
import { ByteWriter, stringSize } from './bytes';
import {
  BEGIN_BORDERS,
  BEGIN_CELL_STYLES,
  BEGIN_CELL_STYLE_XFS,
  BEGIN_CELL_XFS,
  BEGIN_DIFFERENTIAL_FORMATS,
  BEGIN_FILLS,
  BEGIN_FONTS,
  BEGIN_NUMBER_FORMATS,
  BEGIN_STYLE_SHEET,
  BEGIN_TABLE_STYLES,
  BORDER,
  CELL_STYLE,
  END_BORDERS,
  END_CELL_STYLES,
  END_CELL_STYLE_XFS,
  END_CELL_XFS,
  END_DIFFERENTIAL_FORMATS,
  END_FILLS,
  END_FONTS,
  END_NUMBER_FORMATS,
  END_STYLE_SHEET,
  END_TABLE_STYLES,
  FILL,
  FONT,
  NUMBER_FORMAT,
  XF,
} from './records';

type Font = [
  bold: boolean,
  italic: boolean,
  underline: boolean,
  strike: boolean,
  color: string,
  size: number,
  name: string,
];
type Line = [style: number, color: string] | 0;
type Border = [diagonalDown: boolean, diagonalUp: boolean, ...lines: Line[]];
type Xf = [
  font: number,
  fill: number,
  border: number,
  format: number,
  rotation: number,
  indent: number,
  alignment: number,
  applied: number,
];

const FIRST_CUSTOM_FORMAT = 164;
const BUILT_IN_DATE_FORMAT = 14;
const DEFAULT_FONT_NAME = 'Calibri';
const DEFAULT_FONT_SIZE = 11;
const MAX_FONT_NAME = 31;
const MAX_FORMAT_CODE = 255;
const MAX_CELL_XFS = 65_430;
const LAST_FORMAT_ID = 65_535;
const NO_FILL = 'none';
const GRAY_FILL = 'gray125';
const SOLID_PATTERN = 0x01;
const GRAY_PATTERN = 0x11;
const NORMAL_WEIGHT = 0x0190;
const BOLD_WEIGHT = 0x02bc;
const ITALIC_FLAG = 0x02;
const STRIKE_FLAG = 0x08;
const DEFAULT_CHARSET = 0x01;
const OPAQUE_BLACK = 'FF000000';
const BOTTOM_ALIGNED = 2;
const LOCKED = 0x1000;
const HIDDEN = 0x2000;
const WRAP = 0x0040;
const SHRINK = 0x0100;
const STYLE_XF_PARENT = 0xffff;
const DEFAULT_ALIGNMENT = 0x1010;
const HORIZONTAL: Record<string, number> = { left: 1, center: 2, right: 3 };
const VERTICAL: Record<string, number> = { top: 0, middle: 1, bottom: 2 };
const APPLIES_FORMAT = 0x01;
const APPLIES_FONT = 0x02;
const APPLIES_ALIGNMENT = 0x04;
const APPLIES_BORDER = 0x08;
const APPLIES_FILL = 0x10;
const APPLIES_PROTECTION = 0x20;
const SIDE_ORDER = ['top', 'bottom', 'left', 'right', 'diagonal'] as const;
const LINE_STYLES: readonly BorderLine['style'][] = [
  'thin',
  'medium',
  'dashed',
  'dotted',
  'thick',
  'double',
  'hair',
  'mediumDashed',
  'dashDot',
  'mediumDashDot',
  'dashDotDot',
  'mediumDashDotDot',
  'slantDashDot',
];
const FILL_SIZE = 68;
const BORDER_SIZE = 51;
const XF_SIZE = 16;
const NORMAL_STYLE = 'Normal';
const DEFAULT_TABLE_STYLE = 'TableStyleMedium2';
const DEFAULT_PIVOT_STYLE = 'PivotStyleLight16';

class Table<Item> {
  readonly items: Item[] = [];
  private readonly ids = new Map<string, number>();

  add(item: Item): number {
    const key = JSON.stringify(item);
    let id = this.ids.get(key);
    if (id === undefined) {
      id = this.items.length;
      this.ids.set(key, id);
      this.items.push(item);
    }
    return id;
  }
}

const choice = (table: Record<string, number>, value: string | undefined, label: string) => {
  if (value === undefined) return undefined;
  const code = table[value];
  if (code === undefined) {
    throw invalidInput(`${label} "${value}" must be one of ${Object.keys(table).join(', ')}`);
  }
  return code;
};

const fontOf = ({
  bold,
  italic,
  underline,
  strike,
  color,
  fontSize,
  fontName,
}: CellStyle): Font => {
  const name = fontName || DEFAULT_FONT_NAME;
  if (name.length > MAX_FONT_NAME) {
    throw invalidInput(`Font name "${name}" is longer than ${MAX_FONT_NAME} characters`);
  }
  return [
    !!bold,
    !!italic,
    !!underline,
    !!strike,
    color ? normalizeColor(color) : '',
    fontSize ? checkNumber('Font size', fontSize, 1, 409, false) : DEFAULT_FONT_SIZE,
    name,
  ];
};

const isPerSide = (border: BorderSide | BorderSides): border is BorderSides =>
  typeof border === 'object' && border.style === undefined && border.color === undefined;

const lineOf = (spec?: BorderSide): Line => {
  if (!spec) return 0;
  const { style, color }: Partial<BorderLine> = typeof spec === 'string' ? { style: spec } : spec;
  const code = LINE_STYLES.indexOf(style as BorderLine['style']) + 1;
  if (!code) {
    throw invalidInput(
      `Invalid border style "${style ?? JSON.stringify(spec)}": use ${BORDER_STYLES.join(', ')}`
    );
  }
  return [code, color ? normalizeColor(color) : OPAQUE_BLACK];
};

const borderOf = (border: CellStyle['border'] = false): Border => {
  const whole = border === true ? 'thin' : border;
  const sides: BorderSides = !whole
    ? {}
    : isPerSide(whole)
      ? whole
      : Object.fromEntries(BORDER_SIDES.map(side => [side, whole]));
  const { diagonal, diagonalUp, diagonalDown } = sides;
  if (!diagonal !== !(diagonalUp || diagonalDown)) {
    throw invalidInput(
      'A diagonal border needs both a diagonal line and diagonalUp or diagonalDown'
    );
  }
  return [!!diagonalDown, !!diagonalUp, ...SIDE_ORDER.map(side => lineOf(sides[side]))];
};

export class XlsbStyles {
  private readonly fonts = new Table<Font>();
  private readonly fills = new Table<string>();
  private readonly borders = new Table<Border>();
  private readonly formats = new Table<string>();
  private readonly xfs = new Table<Xf>();
  private readonly ids = new Map<string, number>();

  constructor() {
    this.fonts.add(fontOf({}));
    this.fills.add(NO_FILL);
    this.fills.add(GRAY_FILL);
    this.borders.add(borderOf());
    this.xfs.add([0, 0, 0, 0, 0, 0, DEFAULT_ALIGNMENT, 0]);
  }

  styleId(style: CellStyle): number {
    return this.cached(JSON.stringify(style), () => this.register(style));
  }

  dateStyleId(style: CellStyle = {}): number {
    return this.cached(`date${JSON.stringify(style)}`, () =>
      this.register(style, BUILT_IN_DATE_FORMAT)
    );
  }

  write(): Uint8Array {
    const writer = new ByteWriter().record(BEGIN_STYLE_SHEET);
    const formats = this.formats.items;
    if (formats.length > 0) {
      writer.record(BEGIN_NUMBER_FORMATS, 4).u32(formats.length);
      formats.forEach((code, index) => {
        writer
          .record(NUMBER_FORMAT, 2 + stringSize(code))
          .u16(FIRST_CUSTOM_FORMAT + index)
          .string(code);
      });
      writer.record(END_NUMBER_FORMATS);
    }

    writer.record(BEGIN_FONTS, 4).u32(this.fonts.items.length);
    for (const [bold, italic, underline, strike, color, size, name] of this.fonts.items) {
      writer
        .record(FONT, 21 + stringSize(name))
        .u16(Math.round(size * 20))
        .u16((italic ? ITALIC_FLAG : 0) | (strike ? STRIKE_FLAG : 0))
        .u16(bold ? BOLD_WEIGHT : NORMAL_WEIGHT)
        .u16(0)
        .u8(underline ? 1 : 0)
        .u8(0)
        .u8(DEFAULT_CHARSET)
        .u8(0)
        .color(color)
        .u8(0)
        .string(name);
    }
    writer.record(END_FONTS);

    writer.record(BEGIN_FILLS, 4).u32(this.fills.items.length);
    for (const fill of this.fills.items) {
      const pattern = fill === NO_FILL ? 0 : fill === GRAY_FILL ? GRAY_PATTERN : SOLID_PATTERN;
      writer
        .record(FILL, FILL_SIZE)
        .u32(pattern)
        .color(pattern === SOLID_PATTERN ? fill : undefined)
        .color()
        .zeros(FILL_SIZE - 20);
    }
    writer.record(END_FILLS);

    writer.record(BEGIN_BORDERS, 4).u32(this.borders.items.length);
    for (const [diagonalDown, diagonalUp, ...lines] of this.borders.items) {
      writer.record(BORDER, BORDER_SIZE).u8((diagonalDown ? 1 : 0) | (diagonalUp ? 2 : 0));
      for (const line of lines) {
        writer
          .u8(line ? line[0] : 0)
          .u8(0)
          .color(line ? line[1] : undefined);
      }
    }
    writer.record(END_BORDERS);

    writer.record(BEGIN_CELL_STYLE_XFS, 4).u32(1);
    writeXf(writer, STYLE_XF_PARENT, [0, 0, 0, 0, 0, 0, DEFAULT_ALIGNMENT, 0]);
    writer.record(END_CELL_STYLE_XFS);

    writer.record(BEGIN_CELL_XFS, 4).u32(this.xfs.items.length);
    for (const xf of this.xfs.items) writeXf(writer, 0, xf);
    writer.record(END_CELL_XFS);

    writer
      .record(BEGIN_CELL_STYLES, 4)
      .u32(1)
      .record(CELL_STYLE, 8 + stringSize(NORMAL_STYLE))
      .u32(0)
      .u16(1)
      .u8(0)
      .u8(0xff)
      .string(NORMAL_STYLE)
      .record(END_CELL_STYLES);

    writer
      .record(BEGIN_DIFFERENTIAL_FORMATS, 4)
      .u32(0)
      .record(END_DIFFERENTIAL_FORMATS)
      .record(
        BEGIN_TABLE_STYLES,
        4 + stringSize(DEFAULT_TABLE_STYLE) + stringSize(DEFAULT_PIVOT_STYLE)
      )
      .u32(0)
      .string(DEFAULT_TABLE_STYLE)
      .string(DEFAULT_PIVOT_STYLE)
      .record(END_TABLE_STYLES)
      .record(END_STYLE_SHEET);
    return writer.bytes();
  }

  private cached(key: string, register: () => number): number {
    let id = this.ids.get(key);
    if (id === undefined) {
      id = register();
      this.ids.set(key, id);
    }
    return id;
  }

  private register(style: CellStyle, defaultFormat = 0): number {
    const { background, bold, italic, underline, strike, color, fontSize, fontName } = style;
    const numberFormat =
      defaultFormat && style.numberFormat && !isDateFormatCode(style.numberFormat)
        ? undefined
        : style.numberFormat;
    if (numberFormat && numberFormat.length > MAX_FORMAT_CODE) {
      throw invalidInput(
        `Number format "${numberFormat}" is longer than ${MAX_FORMAT_CODE} characters`
      );
    }
    const format = numberFormat
      ? FIRST_CUSTOM_FORMAT + this.formats.add(numberFormat)
      : defaultFormat;
    const font = this.fonts.add(fontOf(style));
    const fill = this.fills.add(background ? normalizeColor(background) : NO_FILL);
    const border = this.borders.add(borderOf(style.border));
    const horizontal = choice(HORIZONTAL, style.align, 'Horizontal alignment') ?? 0;
    const vertical = choice(VERTICAL, style.verticalAlign, 'Vertical alignment') ?? BOTTOM_ALIGNED;
    const rotation = style.textRotation ? rotationCode(style.textRotation) : 0;
    const indent = style.indent ? checkNumber('Indent', style.indent, 0, 250) : 0;
    const alignment =
      horizontal |
      (vertical << 3) |
      (style.wrapText ? WRAP : 0) |
      (style.shrinkToFit ? SHRINK : 0) |
      (style.locked === false ? 0 : LOCKED) |
      (style.hidden ? HIDDEN : 0);
    const applied =
      (format ? APPLIES_FORMAT : 0) |
      (bold || italic || underline || strike || color || fontSize || fontName ? APPLIES_FONT : 0) |
      (style.align ||
      style.verticalAlign ||
      style.wrapText ||
      rotation ||
      indent ||
      style.shrinkToFit
        ? APPLIES_ALIGNMENT
        : 0) |
      (border ? APPLIES_BORDER : 0) |
      (background ? APPLIES_FILL : 0) |
      (style.locked === false || style.hidden ? APPLIES_PROTECTION : 0);
    if (format > LAST_FORMAT_ID) {
      throw invalidInput(
        `An .xlsb file holds at most ${LAST_FORMAT_ID - FIRST_CUSTOM_FORMAT + 1} number formats`
      );
    }
    const id = this.xfs.add([font, fill, border, format, rotation, indent, alignment, applied]);
    if (id >= MAX_CELL_XFS)
      throw invalidInput(`An .xlsb file holds at most ${MAX_CELL_XFS} cell styles`);
    return id;
  }
}

const writeXf = (
  writer: ByteWriter,
  parent: number,
  [font, fill, border, format, rotation, indent, alignment, applied]: Xf
): void => {
  writer
    .record(XF, XF_SIZE)
    .u16(parent)
    .u16(format)
    .u16(font)
    .u16(fill)
    .u16(border)
    .u8(rotation)
    .u8(indent)
    .u16(alignment)
    .u16(applied);
};
