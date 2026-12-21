import { invalidInput } from '../core/errors';
import { escapeXmlAttr } from '../core/xml-escape';
import { normalizeColor } from '../core/style-manager';
import { BORDER_STYLES } from '../core/borders';
import type { BorderLine, BorderSide, BorderStyleName } from '../core/borders';
import { BUILT_IN_TABLE_STYLE, TABLE_BORDER_SIDES, TABLE_STYLE_ELEMENTS } from '../core/rule-names';
import type { TableStylePart } from '../core/parts';
import type {
  TableStyleBorder,
  TableStyleBorderSides,
  TableStyleElement,
  TableStyleElementName,
  TableStyleElements,
} from '../core/types';

export type { TableStylePart } from '../core/parts';

const ELEMENT_FIELDS = ['background', 'color', 'bold', 'italic', 'underline', 'strike', 'border'];

const OUTER_SIDES = ['left', 'right', 'top', 'bottom'] as const;

const sidesOf = (border: TableStyleBorder | undefined): TableStyleBorderSides => {
  if (!border) return {};
  const whole = border === true ? 'thin' : border;
  if (typeof whole === 'string' || (whole as BorderLine).style !== undefined) {
    return Object.fromEntries(OUTER_SIDES.map(side => [side, whole as BorderSide]));
  }
  return whole as TableStyleBorderSides;
};

const lineOf = (side: BorderSide, where: string): BorderLine => {
  const line = typeof side === 'string' ? { style: side } : side;
  if (!BORDER_STYLES.includes(line?.style as BorderStyleName)) {
    throw invalidInput(
      `Invalid border style "${line?.style ?? JSON.stringify(side)}" in ${where}: use ${BORDER_STYLES.join(', ')}`
    );
  }
  return line;
};

const dxfXml = (element: TableStyleElement, where: string): string => {
  const { bold, italic, strike, underline, color, background, border } = element;
  const font =
    (bold ? '<b/>' : '') +
    (italic ? '<i/>' : '') +
    (strike ? '<strike/>' : '') +
    (underline ? '<u/>' : '') +
    (color ? `<color rgb="${normalizeColor(color)}"/>` : '');
  const sides = sidesOf(border);
  const lines = TABLE_BORDER_SIDES.map(side => {
    const value = sides[side];
    if (value === undefined) return '';
    const line = lineOf(value, where);
    return `<${side} style="${line.style}"><color rgb="${line.color ? normalizeColor(line.color) : 'FF000000'}"/></${side}>`;
  }).join('');
  return (
    '    <dxf>' +
    (font && `<font>${font}</font>`) +
    (background
      ? `<fill><patternFill><bgColor rgb="${normalizeColor(background)}"/></patternFill></fill>`
      : '') +
    (lines && `<border>${lines}</border>`) +
    '</dxf>'
  );
};

const checkElement = (element: unknown, where: string): TableStyleElement => {
  if (typeof element !== 'object' || element === null || Array.isArray(element)) {
    throw invalidInput(`${where} must be an object of style fields`);
  }
  const unknown = Object.keys(element).find(key => !ELEMENT_FIELDS.includes(key));
  if (unknown !== undefined) {
    throw invalidInput(`Unknown field "${unknown}" in ${where}: use ${ELEMENT_FIELDS.join(', ')}`);
  }
  const border = (element as TableStyleElement).border;
  if (typeof border === 'object' && border !== null && (border as BorderLine).style === undefined) {
    const side = Object.keys(border).find(
      key => !(TABLE_BORDER_SIDES as readonly string[]).includes(key)
    );
    if (side !== undefined) {
      throw invalidInput(
        `Unknown border side "${side}" in ${where}: use ${TABLE_BORDER_SIDES.join(', ')}`
      );
    }
  }
  dxfXml(element as TableStyleElement, where);
  return { ...(element as TableStyleElement) };
};

const listTableStyles: TableStylePart['list'] = (styles, addDxf) => {
  if (!Array.isArray(styles)) throw invalidInput('tableStyles must be an array of tableStyle()');
  const names = new Set<string>();
  const xml = styles
    .map(style => {
      if ((style as TableStylePart | null)?.kind !== 'tableStyle') {
        throw invalidInput('Create each entry of tableStyles with tableStyle()');
      }
      const key = style.name.toLowerCase();
      if (names.has(key)) throw invalidInput(`Two table styles are named "${style.name}"`);
      names.add(key);
      return (style as TableStyleEntry).xml(addDxf);
    })
    .join('');
  return {
    names,
    xml: `  <tableStyles count="${names.size}" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16">${xml}</tableStyles>`,
  };
};

interface TableStyleEntry extends TableStylePart {
  readonly xml: (addDxf: (dxf: string) => number) => string;
}

export const tableStyle = (name: string, elements: TableStyleElements): TableStylePart => {
  if (
    typeof name !== 'string' ||
    name.trim() === '' ||
    name.length > 255 ||
    name.toLowerCase() === 'none' ||
    BUILT_IN_TABLE_STYLE.test(name)
  ) {
    throw invalidInput(
      `Invalid table style name "${String(name)}": use 1 to 255 characters, not "none" or a built-in style name`
    );
  }
  if (typeof elements !== 'object' || elements === null || Array.isArray(elements)) {
    throw invalidInput(`Table style "${name}" needs an object of elements`);
  }
  const checked: TableStyleElements = {};
  for (const [type, element] of Object.entries(elements)) {
    if (!(TABLE_STYLE_ELEMENTS as readonly string[]).includes(type)) {
      throw invalidInput(
        `Unknown element "${type}" in table style "${name}": use ${TABLE_STYLE_ELEMENTS.join(', ')}`
      );
    }
    if (element !== undefined) {
      checked[type as TableStyleElementName] = checkElement(
        element,
        `${type} of table style "${name}"`
      );
    }
  }
  const types = TABLE_STYLE_ELEMENTS.filter(type => checked[type]);
  const entry: TableStyleEntry = {
    kind: 'tableStyle',
    name,
    elements: checked,
    xml: addDxf =>
      `<tableStyle name="${escapeXmlAttr(name)}" pivot="0" count="${types.length}">${types
        .map(
          type =>
            `<tableStyleElement type="${type}" dxfId="${addDxf(dxfXml(checked[type] as TableStyleElement, type))}"/>`
        )
        .join('')}</tableStyle>`,
    list: listTableStyles,
  };
  return entry;
};
