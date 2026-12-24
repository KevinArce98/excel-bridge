import { isDateNumFmtId } from '../core/date-utils';
import { BUILT_IN_NUMBER_FORMATS } from '../core/number-formats';
import { BORDER_SIDES, BORDER_STYLES } from '../core/borders';
import type { BorderLine, BorderLines, BorderStyleName, ParsedBorder } from '../core/borders';
import type { CellStyle, ConditionalFormatStyle } from '../core/types';
import { isToggleOn, toArray } from './cells';
import { colorResolver } from './colors';
import type { ColorResolver } from './colors';
import { isFlag, isOff } from './sheet-parts';
import type { XmlTree } from './xml';

const isBorderStyleName = (style: unknown): style is BorderStyleName =>
  BORDER_STYLES.includes(style as BorderStyleName);

type RawBorder =
  | (Partial<Record<(typeof BORDER_SIDES)[number] | 'diagonal', RawBorderSide>> & {
      diagonalUp?: string;
      diagonalDown?: string;
    })
  | undefined;

interface RawBorderSide {
  style?: string;
  color?: XmlTree;
}

interface DecodedFont {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string;
  size?: number;
  name?: string;
}

interface DecodedFill {
  fgColor?: string;
  patternType?: string;
}

interface DecodedXf {
  fontId: number;
  fillId: number;
  borderId: number;
  numFmtId: number;
  alignment?: {
    horizontal?: 'left' | 'center' | 'right';
    vertical?: 'top' | 'middle' | 'bottom';
    wrapText?: boolean;
    textRotation?: number;
    indent?: number;
    shrinkToFit?: boolean;
  };
  protection?: Pick<CellStyle, 'locked' | 'hidden'>;
}

export interface StyleSheetData {
  fonts: DecodedFont[];
  fills: DecodedFill[];
  borders: (ParsedBorder | undefined)[];
  customFormats: Record<number, string>;
  cellXfs: DecodedXf[];
  dateStyles: Set<number>;
  date1904: boolean;
  dxfs: ConditionalFormatStyle[];
  color: ColorResolver;
  tree?: XmlTree;
}

const VERTICAL_TEXT = 255;

const rotationDegrees = (code: number): number | undefined =>
  code === VERTICAL_TEXT || (code > 0 && code <= 90)
    ? code
    : code > 90 && code <= 180
      ? 90 - code
      : undefined;

const copyBorder = (border: ParsedBorder): ParsedBorder => {
  if (border === true) return true;
  const copy: BorderLines = { ...border };
  for (const side of [...BORDER_SIDES, 'diagonal'] as const) {
    const line = border[side];
    if (line) copy[side] = { ...line };
  }
  return copy;
};

export const copyCellStyle = (style: CellStyle<ParsedBorder>): CellStyle<ParsedBorder> =>
  style.border === undefined ? { ...style } : { ...style, border: copyBorder(style.border) };

const decodeBorder = (border: RawBorder, color: ColorResolver): ParsedBorder | undefined => {
  const lines: BorderLines = {};
  let plain = 0;
  for (const side of [...BORDER_SIDES, 'diagonal'] as const) {
    const { style, color: sideColor } = border?.[side] ?? {};
    if (!isBorderStyleName(style)) continue;
    const line: BorderLine = { style };
    const hex = color(sideColor) ?? '#000000';
    if (hex.toUpperCase() !== '#000000') line.color = hex;
    lines[side] = line;
    if (style === 'thin' && !line.color && side !== 'diagonal') plain++;
  }
  const up = isFlag(border?.diagonalUp);
  const down = isFlag(border?.diagonalDown);
  if (lines.diagonal && (up || down)) {
    if (up) lines.diagonalUp = true;
    if (down) lines.diagonalDown = true;
  } else {
    delete lines.diagonal;
  }
  return plain === 4 && !lines.diagonal ? true : Object.keys(lines).length > 0 ? lines : undefined;
};

export const decodeStyleSheet = (
  styleSheet: XmlTree | undefined,
  themeXml: string | undefined
): StyleSheetData => {
  const result: StyleSheetData = {
    fonts: [],
    fills: [],
    borders: [],
    customFormats: {},
    cellXfs: [],
    dateStyles: new Set(),
    date1904: false,
    dxfs: [],
    color: colorResolver(undefined, themeXml),
  };
  if (!styleSheet) return result;
  const color = colorResolver(styleSheet, themeXml);
  result.color = color;
  result.tree = styleSheet;

  for (const fmt of toArray(styleSheet.numFmts?.numFmt)) {
    if (fmt.numFmtId !== undefined && fmt.formatCode !== undefined) {
      result.customFormats[Number(fmt.numFmtId)] = String(fmt.formatCode);
    }
  }

  result.fonts = toArray(styleSheet.fonts?.font).map((font: any) =>
    typeof font === 'object' && font !== null
      ? {
          bold: isToggleOn(font.b),
          italic: isToggleOn(font.i),
          underline: isToggleOn(font.u),
          strike: isToggleOn(font.strike),
          color: color(font.color),
          size: font.sz?.val !== undefined ? Number(font.sz.val) : undefined,
          name: font.name?.val !== undefined ? String(font.name.val) : undefined,
        }
      : {}
  );

  result.fills = toArray(styleSheet.fills?.fill).map((fill: any) => {
    const patternFill = fill?.patternFill;
    return {
      patternType: patternFill?.patternType,
      fgColor: color(patternFill?.fgColor),
    };
  });

  result.borders = toArray(styleSheet.borders?.border).map(border => decodeBorder(border, color));

  const xfs = toArray(styleSheet.cellXfs?.xf);
  result.cellXfs = xfs.map((xf: any) => {
    const alignment = xf?.alignment;
    const protection = xf?.protection;
    const locked = isOff(protection?.locked);
    const hidden = isFlag(protection?.hidden);
    return {
      fontId: xf?.fontId !== undefined ? Number(xf.fontId) : 0,
      fillId: xf?.fillId !== undefined ? Number(xf.fillId) : 0,
      borderId: xf?.borderId !== undefined ? Number(xf.borderId) : 0,
      numFmtId: xf?.numFmtId !== undefined ? Number(xf.numFmtId) : 0,
      alignment: alignment
        ? {
            horizontal: alignment.horizontal,
            vertical: alignment.vertical === 'center' ? 'middle' : alignment.vertical,
            wrapText: isFlag(alignment.wrapText),
            textRotation: rotationDegrees(Number(alignment.textRotation)),
            indent: Number(alignment.indent),
            shrinkToFit: isFlag(alignment.shrinkToFit),
          }
        : undefined,
      protection:
        locked || hidden
          ? { ...(locked ? { locked: false } : {}), ...(hidden ? { hidden: true } : {}) }
          : undefined,
    };
  });

  result.cellXfs.forEach((xf, index) => {
    if (isDateNumFmtId(xf.numFmtId, result.customFormats)) {
      result.dateStyles.add(index);
    }
  });

  result.dxfs = toArray(styleSheet.dxfs?.dxf).map((dxf: any) => {
    const style: ConditionalFormatStyle = {};
    const font = dxf?.font;
    if (font) {
      if (isToggleOn(font.b)) style.bold = true;
      if (isToggleOn(font.i)) style.italic = true;
      const fontColor = color(font.color);
      if (fontColor) style.color = fontColor;
    }
    const background = color(dxf?.fill?.patternFill?.bgColor);
    if (background) style.background = background;
    return style;
  });

  return result;
};

export const decodeCellStyle = (
  styleIndex: number | undefined,
  styleSheet: StyleSheetData
): CellStyle<ParsedBorder> | undefined => {
  if (styleIndex === undefined) return undefined;

  const xf = styleSheet.cellXfs[styleIndex];
  if (!xf) return undefined;

  const numberFormat =
    styleSheet.customFormats[xf.numFmtId] ?? BUILT_IN_NUMBER_FORMATS[xf.numFmtId];
  const isPlainDate =
    styleSheet.dateStyles.has(styleIndex) &&
    !numberFormat &&
    !xf.fontId &&
    !xf.fillId &&
    !xf.borderId &&
    !xf.alignment &&
    !xf.protection;
  if (isPlainDate) return undefined;

  const font = styleSheet.fonts[xf.fontId];
  const fill = styleSheet.fills[xf.fillId];
  const border = styleSheet.borders[xf.borderId];

  const style: CellStyle<ParsedBorder> = {};

  if (font?.bold) style.bold = true;
  if (font?.italic) style.italic = true;
  if (font?.underline) style.underline = true;
  if (font?.strike) style.strike = true;
  if (font?.color) style.color = font.color;
  if (font?.size) style.fontSize = font.size;
  if (font?.name) style.fontName = font.name;

  if (fill?.patternType === 'solid' && fill.fgColor) {
    style.background = fill.fgColor;
  }

  if (border) style.border = border;

  if (xf.alignment) {
    const { horizontal, vertical, wrapText, textRotation, indent = 0, shrinkToFit } = xf.alignment;
    if (horizontal) style.align = horizontal;
    if (vertical) style.verticalAlign = vertical;
    if (textRotation) style.textRotation = textRotation;
    if (wrapText) style.wrapText = true;
    if (Number.isInteger(indent) && indent > 0 && indent <= 250) style.indent = indent;
    if (shrinkToFit) style.shrinkToFit = true;
  }

  if (numberFormat) style.numberFormat = numberFormat;
  Object.assign(style, xf.protection);

  return Object.keys(style).length > 0 ? style : undefined;
};
