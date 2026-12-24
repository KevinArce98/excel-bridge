import { relationshipIdOf } from '../core/package-paths';
import {
  BUILT_IN_TABLE_STYLE,
  DEFAULT_TABLE_STYLE,
  TABLE_BORDER_SIDES,
  TABLE_STYLE_ELEMENTS,
  TABLE_STYLE_FLAGS,
  TOTALS_ROW_FUNCTION,
  isTableStyle,
} from '../core/rule-names';
import { BORDER_STYLES } from '../core/borders';
import type { BorderLine, BorderStyleName } from '../core/borders';
import type {
  TableDefinition,
  TableStyleBorderSides,
  TableStyleDefinition,
  TableStyleElement,
  TableStyleElementName,
  TableStyleElements,
  TotalsRowFunction,
} from '../core/types';
import { decodeEscapes, extractText, isToggleOn, toArray } from './cells';
import type { ColorResolver } from './colors';
import { isFlag, isOff, parseOptionalPart } from './sheet-parts';
import type { SheetPartReader, SheetRelationship } from './sheet-parts';
import type { XmlTree } from './xml';

export interface ReadTablesPart extends SheetPartReader<'readTables', TableDefinition> {
  readonly styles: (
    styleSheet: XmlTree | undefined,
    color: ColorResolver
  ) => TableStyleDefinition[];
}

const readSheetTables = (
  worksheet: XmlTree | undefined,
  relationships: SheetRelationship[],
  files: Record<string, string>
): TableDefinition[] =>
  toArray(worksheet?.tableParts?.tablePart).flatMap((part: unknown) => {
    const id = relationshipIdOf(part);
    const relationship = relationships.find(entry => entry.kind === 'table' && entry.id === id);
    const tree = parseOptionalPart(relationship && files[relationship.target])?.table;
    const name = tree?.displayName ?? tree?.name;
    if (!tree?.ref || !name || isOff(tree.headerRowCount)) return [];
    const definition: TableDefinition = { range: String(tree.ref), name: String(name) };
    const info = tree.tableStyleInfo;
    const style = info?.name === undefined ? 'none' : String(info.name);
    const known = isTableStyle(style) || !BUILT_IN_TABLE_STYLE.test(style);
    if (known && style !== DEFAULT_TABLE_STYLE && style.trim() !== '') definition.style = style;
    if (info && typeof info === 'object') {
      for (const flag of TABLE_STYLE_FLAGS) {
        const on = isFlag(info[flag]);
        if (on !== (flag === 'showRowStripes')) definition[flag] = on;
      }
    }
    const columns = toArray(tree.tableColumns?.tableColumn);
    const headerOf = (column: XmlTree) => decodeEscapes(String(column?.name ?? ''));
    const calculated: Record<string, string> = {};
    for (const column of columns) {
      const formula = extractText(column?.calculatedColumnFormula);
      if (formula) calculated[headerOf(column)] = formula;
    }
    if (Object.keys(calculated).length > 0) definition.calculatedColumns = calculated;
    if (Number(tree.totalsRowCount) > 0) {
      const totals: NonNullable<TableDefinition['totalsRow']> = {};
      for (const column of columns) {
        const header = headerOf(column);
        const formula = extractText(column?.totalsRowFormula);
        if (TOTALS_ROW_FUNCTION.test(column?.totalsRowFunction)) {
          totals[header] = column.totalsRowFunction as TotalsRowFunction;
        } else if (column?.totalsRowFunction === 'custom' && formula) {
          totals[header] = { formula };
        } else if (column?.totalsRowLabel !== undefined) {
          totals[header] = { label: decodeEscapes(String(column.totalsRowLabel)) };
        }
      }
      definition.totalsRow = totals;
    }
    return [definition];
  });

const isBorderStyle = (style: unknown): style is BorderStyleName =>
  BORDER_STYLES.includes(style as BorderStyleName);

const elementOf = (dxf: XmlTree | undefined, color: ColorResolver): TableStyleElement => {
  const element: TableStyleElement = {};
  const font = dxf?.font;
  if (isToggleOn(font?.b)) element.bold = true;
  if (isToggleOn(font?.i)) element.italic = true;
  if (isToggleOn(font?.u)) element.underline = true;
  if (isToggleOn(font?.strike)) element.strike = true;
  const fontColor = color(font?.color);
  if (fontColor) element.color = fontColor;
  const fill = dxf?.fill?.patternFill;
  const background =
    color(fill?.bgColor) ?? (fill?.patternType === 'solid' ? color(fill?.fgColor) : undefined);
  if (background) element.background = background;
  const border: TableStyleBorderSides = {};
  for (const side of TABLE_BORDER_SIDES) {
    const line = dxf?.border?.[side];
    if (!isBorderStyle(line?.style)) continue;
    const parsed: BorderLine = { style: line.style };
    const lineColor = color(line.color);
    if (lineColor && lineColor.toUpperCase() !== '#000000') parsed.color = lineColor;
    border[side] = parsed;
  }
  if (Object.keys(border).length > 0) element.border = border;
  return element;
};

const readTableStyles = (
  styleSheet: XmlTree | undefined,
  color: ColorResolver
): TableStyleDefinition[] => {
  const dxfs = toArray(styleSheet?.dxfs?.dxf);
  return toArray(styleSheet?.tableStyles?.tableStyle).flatMap((style: XmlTree) => {
    const name = style?.name;
    if (typeof name !== 'string' || !name.trim() || isOff(style.table) || isTableStyle(name)) {
      return [];
    }
    const elements: TableStyleElements = {};
    for (const entry of toArray(style.tableStyleElement)) {
      const type = entry?.type as TableStyleElementName;
      if (!TABLE_STYLE_ELEMENTS.includes(type)) continue;
      elements[type] = elementOf(
        entry.dxfId === undefined ? undefined : dxfs[Number(entry.dxfId)],
        color
      );
    }
    return [{ name, elements }];
  });
};

export const readTables = (): ReadTablesPart => ({
  kind: 'readTables',
  relationships: ['table'],
  read: readSheetTables,
  styles: readTableStyles,
});
