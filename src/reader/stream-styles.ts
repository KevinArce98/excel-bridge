import type { ParsedBorder } from '../core/borders';
import type { CellStyle } from '../core/types';
import { copyCellStyle, decodeCellStyle, decodeStyleSheet } from './styles';
import type { XmlTree } from './xml';

export interface ReadStreamStylesPart {
  readonly kind: 'readStreamStyles';
  readonly prepare: (
    styles: XmlTree | undefined,
    themeXml: string | undefined
  ) => (styleIndex: number) => CellStyle<ParsedBorder> | undefined;
}

export const readStreamStyles = (): ReadStreamStylesPart => ({
  kind: 'readStreamStyles',
  prepare: (styles, themeXml) => {
    const styleSheet = decodeStyleSheet(styles?.styleSheet, themeXml);
    const decoded = new Map<number, CellStyle<ParsedBorder> | undefined>();
    return styleIndex => {
      if (!decoded.has(styleIndex)) {
        decoded.set(styleIndex, decodeCellStyle(styleIndex, styleSheet));
      }
      const style = decoded.get(styleIndex);
      return style && copyCellStyle(style);
    };
  },
});
