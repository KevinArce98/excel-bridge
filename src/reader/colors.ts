import { toArray } from './cells';
import { parseXml } from './xml';
import type { XmlTree } from './xml';

export type ColorResolver = (color: unknown) => string | undefined;

const BASIC_COLORS = '000000FFFFFFFF000000FF000000FFFFFF00FF00FF00FFFF';

const OTHER_INDEXED_COLORS =
  '800000008000000080808000800080008080C0C0C08080809999FF993366FFFFCCCCFFFF660066FF80800066CCCCCCFF000080FF00FFFFFF0000FFFF8000808000000080800000FF00CCFFCCFFFFCCFFCCFFFF9999CCFFFF99CCCC99FFFFCC993366FF33CCCC99CC00FFCC00FF9900FF6600666699969696003366339966003300333300993300993366333399333333000000FFFFFF';

export const defaultIndexedColors = (): string[] =>
  (BASIC_COLORS + BASIC_COLORS + OTHER_INDEXED_COLORS).match(/.{6}/g) as string[];

const THEME_SLOTS = [
  'lt1',
  'dk1',
  'lt2',
  'dk2',
  'accent1',
  'accent2',
  'accent3',
  'accent4',
  'accent5',
  'accent6',
  'hlink',
  'folHlink',
];

const HEX_COLOR = /^[0-9A-Fa-f]{6}$/;

const rgbOf = (argb: string): string => (argb.length === 8 ? argb.slice(2) : argb);

export const withTint = (hex: string, tint: number): string => {
  const [red, green, blue] = [0, 2, 4].map(at => parseInt(hex.slice(at, at + 2), 16) / 255);
  const max = Math.max(red, green, blue);
  const min = Math.min(red, green, blue);
  const chroma = max - min;
  const lightness = (max + min) / 2;
  const saturation = chroma === 0 ? 0 : chroma / (1 - Math.abs(2 * lightness - 1));
  const hue =
    chroma === 0
      ? 0
      : max === red
        ? ((green - blue) / chroma + 6) % 6
        : max === green
          ? (blue - red) / chroma + 2
          : (red - green) / chroma + 4;
  const tinted = tint < 0 ? lightness * (1 + tint) : lightness * (1 - tint) + tint;
  const amplitude = saturation * Math.min(tinted, 1 - tinted);
  return [0, 8, 4]
    .map(offset => {
      const position = (offset + hue * 2) % 12;
      const channel = tinted - amplitude * Math.max(-1, Math.min(position - 3, 9 - position, 1));
      return Math.min(255, Math.max(0, Math.round(channel * 255)))
        .toString(16)
        .padStart(2, '0');
    })
    .join('')
    .toUpperCase();
};

const themeColorsOf = (themeXml: string | undefined): Array<string | undefined> => {
  let scheme: XmlTree | undefined;
  try {
    scheme = themeXml ? parseXml(themeXml).theme?.themeElements?.clrScheme : undefined;
  } catch {
    scheme = undefined;
  }
  return THEME_SLOTS.map(slot => {
    const entry = scheme?.[slot];
    const value = entry?.srgbClr?.val ?? entry?.sysClr?.lastClr;
    return value === undefined ? undefined : String(value);
  });
};

export const colorResolver = (
  styleSheet: XmlTree | undefined,
  themeXml: string | undefined
): ColorResolver => {
  const indexed = defaultIndexedColors();
  toArray(styleSheet?.colors?.indexedColors?.rgbColor).forEach((color: XmlTree, index) => {
    if (color?.rgb !== undefined) indexed[index] = rgbOf(String(color.rgb));
  });
  let theme: Array<string | undefined> | undefined;

  return color => {
    if (!color || typeof color !== 'object') return undefined;
    const { rgb, theme: themeIndex, indexed: indexedIndex, tint } = color as XmlTree;
    const hex =
      rgb !== undefined
        ? rgbOf(String(rgb))
        : themeIndex !== undefined
          ? (theme ??= themeColorsOf(themeXml))[Number(themeIndex)]
          : indexedIndex !== undefined
            ? indexed[Number(indexedIndex)]
            : undefined;
    if (hex === undefined) return undefined;
    const amount = Number(tint);
    return `#${amount && HEX_COLOR.test(hex) ? withTint(hex, amount) : hex}`;
  };
};
