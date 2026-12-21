import { BORDER_STYLES } from '../core/borders';
import type { BorderLine, BorderSide, BorderSides, BorderStyleName } from '../core/borders';
import { isDateFormatCode } from '../core/date-utils';
import { invalidInput } from '../core/errors';
import { BUILT_IN_NUMBER_FORMATS } from '../core/number-formats';
import { checkNumber } from '../core/sheet-setup';
import { normalizeColor } from '../core/style-manager';
import type { CellStyle } from '../core/types';
import { defaultIndexedColors } from '../reader/colors';
import type { RecordWriter } from './biff-writer';

const FONT = 0x0031;
const FORMAT = 0x041e;
const XF = 0x00e0;
const STYLE = 0x0293;
const PALETTE = 0x0092;

const DEFAULT_FONT_NAME = 'Calibri';
const DEFAULT_FONT_SIZE = 11;
const DEFAULT_FONT_RECORDS = 4;
const FIRST_CUSTOM_FONT = 5;
const STYLE_XF_COUNT = 15;
export const DEFAULT_CELL_XF = 15;
const FIRST_CUSTOM_FORMAT = 164;
const DATE_FORMAT = 14;
const MAX_XF_COUNT = 4050;
const MAX_FONT_COUNT = 510;
const AUTOMATIC_FONT_COLOR = 0x7fff;
const AUTOMATIC_COLOR = 64;
const WINDOW_BACKGROUND = 65;
const FIRST_PALETTE_INDEX = 8;
const PALETTE_SIZE = 56;
const VERTICAL_TEXT = 255;
const MAX_INDENT = 15;

const BORDER_CODES: Record<BorderStyleName, number> = {
  thin: 1,
  medium: 2,
  dashed: 3,
  dotted: 4,
  thick: 5,
  double: 6,
  hair: 7,
  mediumDashed: 8,
  dashDot: 9,
  mediumDashDot: 10,
  dashDotDot: 11,
  mediumDashDotDot: 12,
  slantDashDot: 13,
};

const ALIGN_CODES = { left: 1, center: 2, right: 3 } as const;
const VERTICAL_ALIGN_CODES = { top: 0, middle: 1, bottom: 2 } as const;

const STYLE_FIELDS: Array<keyof CellStyle> = [
  'background',
  'border',
  'bold',
  'italic',
  'underline',
  'strike',
  'color',
  'fontSize',
  'fontName',
  'align',
  'verticalAlign',
  'wrapText',
  'textRotation',
  'indent',
  'shrinkToFit',
  'numberFormat',
  'locked',
  'hidden',
];

export interface FontSpec {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string;
  fontSize?: number;
  fontName?: string;
}

interface Line {
  code: number;
  color?: string;
}

interface XfSpec {
  font: number;
  format: number;
  style: CellStyle;
  left?: Line;
  right?: Line;
  top?: Line;
  bottom?: Line;
  diagonal?: Line;
  diagonalFlags: number;
  background?: string;
}

const rgb = (color: string): string => normalizeColor(color).slice(2);

const borderLine = (spec: BorderSide | undefined): Line | undefined => {
  if (!spec) return undefined;
  const { style, color }: Partial<BorderLine> = typeof spec === 'string' ? { style: spec } : spec;
  if (!style || !BORDER_STYLES.includes(style)) {
    throw invalidInput(
      `Invalid border style "${style ?? JSON.stringify(spec)}": use ${BORDER_STYLES.join(', ')}`
    );
  }
  return { code: BORDER_CODES[style], ...(color ? { color: rgb(color) } : {}) };
};

const borderSides = (border: CellStyle['border']): BorderSides => {
  const whole = border === true ? 'thin' : border;
  if (!whole) return {};
  const isPerSide =
    typeof whole === 'object' && whole.style === undefined && whole.color === undefined;
  if (isPerSide) return whole as BorderSides;
  const side = whole as BorderSide;
  return { left: side, right: side, top: side, bottom: side };
};

const rotationCode = (degrees: number): number => {
  if (degrees === VERTICAL_TEXT) return degrees;
  if (!Number.isInteger(degrees) || degrees < -90 || degrees > 90) {
    throw invalidInput(
      `Text rotation ${degrees} must be a whole number from -90 to 90, or 255 for vertical text`
    );
  }
  return degrees < 0 ? 90 - degrees : degrees;
};

const fontKey = (font: FontSpec): string =>
  JSON.stringify([
    font.bold,
    font.italic,
    font.underline,
    font.strike,
    font.color,
    font.fontSize,
    font.fontName,
  ]);

const hasFont = (font: FontSpec): boolean =>
  !!(
    font.bold ||
    font.italic ||
    font.underline ||
    font.strike ||
    font.color ||
    font.fontSize ||
    font.fontName
  );

const colorDistance = (left: string, right: string): number =>
  [0, 2, 4].reduce((total, at) => {
    const difference = parseInt(left.slice(at, at + 2), 16) - parseInt(right.slice(at, at + 2), 16);
    return total + difference * difference;
  }, 0);

export class XlsStyles {
  private fonts: FontSpec[] = [];
  private fontIndexes = new Map<string, number>();
  private formats = new Map<string, number>();
  private xfs: XfSpec[] = [];
  private xfIndexes = new Map<string, number>();
  private colors = new Set<string>();

  font(spec: FontSpec): number {
    if (!hasFont(spec)) return 0;
    const font: FontSpec = {
      bold: spec.bold || undefined,
      italic: spec.italic || undefined,
      underline: spec.underline || undefined,
      strike: spec.strike || undefined,
      color: spec.color ? rgb(spec.color) : undefined,
      fontSize: spec.fontSize || undefined,
      fontName: spec.fontName || undefined,
    };
    const key = fontKey(font);
    let index = this.fontIndexes.get(key);
    if (index === undefined) {
      if (this.fonts.length >= MAX_FONT_COUNT) {
        throw invalidInput(`A .xls workbook holds at most ${MAX_FONT_COUNT} different fonts`);
      }
      index = FIRST_CUSTOM_FONT + this.fonts.length;
      this.fonts.push(font);
      this.fontIndexes.set(key, index);
      if (font.color) this.colors.add(font.color);
    }
    return index;
  }

  private format(code: string | undefined, isDateValue: boolean): number {
    if (isDateValue && !(code && isDateFormatCode(code))) return DATE_FORMAT;
    if (!code || code.toLowerCase() === 'general') return 0;
    for (const [id, builtIn] of Object.entries(BUILT_IN_NUMBER_FORMATS)) {
      if (builtIn === code) return Number(id);
    }
    let id = this.formats.get(code);
    if (id === undefined) {
      id = FIRST_CUSTOM_FORMAT + this.formats.size;
      this.formats.set(code, id);
    }
    return id;
  }

  xf(style: CellStyle | undefined, isDateValue: boolean): number {
    if (!style && !isDateValue) return DEFAULT_CELL_XF;
    const cellStyle = style ?? {};
    const key = `${isDateValue ? 'd' : ''}${JSON.stringify(STYLE_FIELDS.map(field => cellStyle[field]))}`;
    let index = this.xfIndexes.get(key);
    if (index !== undefined) return index;
    const sides = borderSides(cellStyle.border);
    const { diagonal, diagonalUp, diagonalDown } = sides;
    if (!diagonal !== !(diagonalUp || diagonalDown)) {
      throw invalidInput(
        'A diagonal border needs both a diagonal line and diagonalUp or diagonalDown'
      );
    }
    if (cellStyle.textRotation) rotationCode(cellStyle.textRotation);
    if (cellStyle.indent) checkNumber('Indent', cellStyle.indent, 0, 250);
    const spec: XfSpec = {
      font: this.font(cellStyle),
      format: this.format(cellStyle.numberFormat, isDateValue),
      style: cellStyle,
      left: borderLine(sides.left),
      right: borderLine(sides.right),
      top: borderLine(sides.top),
      bottom: borderLine(sides.bottom),
      diagonal: borderLine(diagonal),
      diagonalFlags: (diagonalDown ? 1 : 0) | (diagonalUp ? 2 : 0),
      background: cellStyle.background ? rgb(cellStyle.background) : undefined,
    };
    for (const line of [spec.left, spec.right, spec.top, spec.bottom, spec.diagonal]) {
      if (line?.color) this.colors.add(line.color);
    }
    if (spec.background) this.colors.add(spec.background);
    if (this.xfs.length + DEFAULT_CELL_XF + 1 >= MAX_XF_COUNT) {
      throw invalidInput(`A .xls workbook holds at most ${MAX_XF_COUNT} different cell styles`);
    }
    index = DEFAULT_CELL_XF + 1 + this.xfs.length;
    this.xfs.push(spec);
    this.xfIndexes.set(key, index);
    return index;
  }

  private palette(): { colorIndex: (color: string | undefined) => number; custom?: string[] } {
    const palette = defaultIndexedColors().slice(
      FIRST_PALETTE_INDEX,
      FIRST_PALETTE_INDEX + PALETTE_SIZE
    );
    const indexes = new Map<string, number>();
    const pending: string[] = [];
    for (const color of this.colors) {
      const at = palette.indexOf(color);
      if (at >= 0) indexes.set(color, at + FIRST_PALETTE_INDEX);
      else pending.push(color);
    }
    const used = new Set(indexes.values());
    let slot = FIRST_PALETTE_INDEX + PALETTE_SIZE - 1;
    for (const color of pending) {
      while (slot >= FIRST_PALETTE_INDEX && used.has(slot)) slot--;
      if (slot < FIRST_PALETTE_INDEX) break;
      palette[slot - FIRST_PALETTE_INDEX] = color;
      indexes.set(color, slot);
      used.add(slot);
      slot--;
    }
    for (const color of pending) {
      if (indexes.has(color)) continue;
      let nearest = 0;
      palette.forEach((candidate, index) => {
        if (colorDistance(candidate, color) < colorDistance(palette[nearest], color)) {
          nearest = index;
        }
      });
      indexes.set(color, nearest + FIRST_PALETTE_INDEX);
    }
    return {
      colorIndex: color => (color ? (indexes.get(color) ?? AUTOMATIC_COLOR) : AUTOMATIC_COLOR),
      ...(pending.length > 0 ? { custom: palette } : {}),
    };
  }

  write(out: RecordWriter): void {
    const { colorIndex, custom } = this.palette();
    const writeFont = (font: FontSpec) =>
      out.record(FONT, writer => {
        const size = font.fontSize ?? DEFAULT_FONT_SIZE;
        writer
          .u16(Math.min(Math.max(Math.round(size * 20), 20), 8191))
          .u16((font.italic ? 0x02 : 0) | (font.strike ? 0x08 : 0))
          .u16(font.color ? colorIndex(font.color) : AUTOMATIC_FONT_COLOR)
          .u16(font.bold ? 700 : 400)
          .u16(0)
          .u8(font.underline ? 1 : 0)
          .u8(font.fontName ? 0 : 2)
          .u8(0)
          .u8(0)
          .shortString((font.fontName ?? DEFAULT_FONT_NAME).slice(0, 255));
      });
    for (let index = 0; index < DEFAULT_FONT_RECORDS; index++) writeFont({});
    this.fonts.forEach(writeFont);

    for (const [code, id] of this.formats) {
      out.record(FORMAT, writer => writer.u16(id).longString(code));
    }

    for (let index = 0; index < STYLE_XF_COUNT; index++) {
      out.record(XF, writer =>
        writer
          .u16(0)
          .u16(0)
          .u16(0xfff5)
          .u8(0x20)
          .u8(0)
          .u8(0)
          .u8(index === 0 ? 0 : 0xf4)
          .u32(0)
          .u32(0)
          .u16(AUTOMATIC_COLOR | (WINDOW_BACKGROUND << 7))
      );
    }
    out.record(XF, writer =>
      writer
        .u16(0)
        .u16(0)
        .u16(0x0001)
        .u8(0x20)
        .zeros(3)
        .u32(0)
        .u32(0)
        .u16(AUTOMATIC_COLOR | (WINDOW_BACKGROUND << 7))
    );
    for (const spec of this.xfs) {
      const { style } = spec;
      const lineCode = (line?: Line) => line?.code ?? 0;
      const lineColor = (line?: Line) => (line ? colorIndex(line.color) : 0);
      const hasAlignment = !!(
        style.align ||
        style.verticalAlign ||
        style.wrapText ||
        style.textRotation ||
        style.indent ||
        style.shrinkToFit
      );
      const hasBorder = !!(spec.left || spec.right || spec.top || spec.bottom || spec.diagonal);
      const hasProtection = style.locked === false || !!style.hidden;
      out.record(XF, writer =>
        writer
          .u16(spec.font)
          .u16(spec.format)
          .u16((style.locked === false ? 0 : 0x0001) | (style.hidden ? 0x0002 : 0))
          .u8(
            (style.align ? ALIGN_CODES[style.align] : 0) |
              (style.wrapText ? 0x08 : 0) |
              ((style.verticalAlign ? VERTICAL_ALIGN_CODES[style.verticalAlign] : 2) << 4)
          )
          .u8(style.textRotation ? rotationCode(style.textRotation) : 0)
          .u8(Math.min(style.indent ?? 0, MAX_INDENT) | (style.shrinkToFit ? 0x10 : 0))
          .u8(
            (spec.format ? 0x04 : 0) |
              (spec.font ? 0x08 : 0) |
              (hasAlignment ? 0x10 : 0) |
              (hasBorder ? 0x20 : 0) |
              (spec.background ? 0x40 : 0) |
              (hasProtection ? 0x80 : 0)
          )
          .u32(
            lineCode(spec.left) |
              (lineCode(spec.right) << 4) |
              (lineCode(spec.top) << 8) |
              (lineCode(spec.bottom) << 12) |
              (lineColor(spec.left) << 16) |
              (lineColor(spec.right) << 23) |
              (spec.diagonalFlags << 30)
          )
          .u32(
            lineColor(spec.top) |
              (lineColor(spec.bottom) << 7) |
              (lineColor(spec.diagonal) << 14) |
              (lineCode(spec.diagonal) << 21) |
              ((spec.background ? 1 : 0) << 26)
          )
          .u16(
            (spec.background ? colorIndex(spec.background) : AUTOMATIC_COLOR) |
              (WINDOW_BACKGROUND << 7)
          )
      );
    }

    out.record(STYLE, writer => writer.u16(0x8000).u8(0).u8(0xff));
    if (custom) {
      out.record(PALETTE, writer => {
        writer.u16(PALETTE_SIZE);
        for (const color of custom) {
          writer.u8(parseInt(color.slice(0, 2), 16));
          writer.u8(parseInt(color.slice(2, 4), 16));
          writer.u8(parseInt(color.slice(4, 6), 16));
          writer.u8(0);
        }
      });
    }
  }
}
