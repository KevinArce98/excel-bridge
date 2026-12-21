import { invalidInput } from '../core/errors';
import { normalizeColor } from '../core/style-manager';
import { normalizeSqref } from '../core/sqref';
import { EXCEL_2010_ICON_SET, EXCEL_2010_OPTION, ICON_SET } from '../core/rule-names';
import {
  AXIS_COLOR,
  CONDITIONAL_FORMATTINGS_URI,
  DEFAULT_MAX_LENGTH,
  DEFAULT_MIN_LENGTH,
  NEGATIVE_BAR_COLOR,
  RULE_LINK_URI,
  X14_NAMESPACE,
  XM_NAMESPACE,
  iconCount,
  isIcon,
} from '../core/excel2010';
import { dataBarXml, defaultThresholds, ruleXml, thresholdXml } from '../core/xml-templates';
import type {
  ConditionalFormatExtension,
  ConditionalFormatThreshold,
  DataBarConditionalFormat,
  DataBarOptions,
  DataBarThreshold,
  FormatExtensionSheet,
  IconSetConditionalFormat,
  IconSetOptions,
} from '../core/types';

const DATA_BAR_OPTIONS = [
  'color',
  'min',
  'max',
  'showValue',
  'gradient',
  'borderColor',
  'negativeFillColor',
  'negativeBorderColor',
  'axisColor',
  'axisPosition',
  'direction',
  'minLength',
  'maxLength',
] as const;

const ICON_SET_OPTIONS = ['iconSet', 'thresholds', 'reverse', 'showValue', 'icons'] as const;

const AXIS_POSITIONS = ['automatic', 'middle', 'none'];
const DIRECTIONS = ['context', 'leftToRight', 'rightToLeft'];
const COLOR_OPTIONS = [
  'color',
  'borderColor',
  'negativeFillColor',
  'negativeBorderColor',
  'axisColor',
] as const;

const pick = <T extends object>(options: T, keys: readonly (keyof T)[]): Partial<T> => {
  const picked: Partial<T> = {};
  for (const key of keys) {
    if (options[key] !== undefined) picked[key] = options[key];
  }
  return picked;
};

const usesExcel2010 = (format: DataBarConditionalFormat | IconSetConditionalFormat): boolean => {
  const options = format as unknown as Record<string, { type?: string } | undefined>;
  return [
    options.min?.type,
    options.max?.type,
    options.iconSet,
    ...Object.keys(options).filter(key => options[key] !== undefined),
  ].some(name => EXCEL_2010_OPTION.test(String(name)));
};

const ruleId = (sheet: FormatExtensionSheet): string => {
  const counts = sheet.counters.counts;
  counts.excel2010 = (counts.excel2010 ?? 0) + 1;
  return `{9A5D7E00-0E14-4F2B-8C1D-${counts.excel2010.toString(16).toUpperCase().padStart(12, '0')}}`;
};

const x14Threshold = (threshold: DataBarThreshold, range: string): string => {
  const { type } = threshold;
  if (type === 'autoMin' || type === 'autoMax') return `<x14:cfvo type="${type}"/>`;
  const value = /val="([^"]*)"/.exec(
    thresholdXml(threshold as ConditionalFormatThreshold, range)
  )?.[1];
  return value === undefined
    ? `<x14:cfvo type="${type}"/>`
    : `<x14:cfvo type="${type}"><xm:f>${value}</xm:f></x14:cfvo>`;
};

const colorXml = (name: string, color: string): string =>
  `<x14:${name} rgb="${normalizeColor(color)}"/>`;

const formattingsList = (rules: string): string =>
  `\n  <extLst><ext uri="${CONDITIONAL_FORMATTINGS_URI}" xmlns:x14="${X14_NAMESPACE}"><x14:conditionalFormattings>${rules}</x14:conditionalFormattings></ext></extLst>`;

const addRule = (
  sheet: FormatExtensionSheet,
  sqref: string,
  open: string,
  body: string
): string => {
  const id = ruleId(sheet);
  sheet.rules += `<x14:conditionalFormatting xmlns:xm="${XM_NAMESPACE}">${open} id="${id}">${body}</x14:cfRule><xm:sqref>${sqref}</xm:sqref></x14:conditionalFormatting>`;
  sheet.list = formattingsList;
  return id;
};

const attribute = (name: string, value: unknown, skip?: unknown): string =>
  value === undefined || value === skip ? '' : ` ${name}="${value}"`;

const dataBarRule = (
  bar: DataBarConditionalFormat,
  priority: number,
  sqref: string,
  sheet: FormatExtensionSheet
): string => {
  const min = bar.min ?? { type: 'min' };
  const max = bar.max ?? { type: 'max' };
  const border = bar.borderColor !== undefined;
  const id = addRule(
    sheet,
    sqref,
    '<x14:cfRule type="dataBar"',
    `<x14:dataBar${attribute('minLength', bar.minLength)}${attribute('maxLength', bar.maxLength)}${attribute('showValue', bar.showValue === false ? 0 : undefined)}${border ? ' border="1"' : ''}${attribute('gradient', bar.gradient === false ? 0 : undefined)}${attribute('direction', bar.direction, 'context')}${border ? ' negativeBarBorderColorSameAsPositive="0"' : ''}${attribute('axisPosition', bar.axisPosition, 'automatic')}>` +
      x14Threshold(min, bar.range) +
      x14Threshold(max, bar.range) +
      (border ? colorXml('borderColor', bar.borderColor as string) : '') +
      colorXml('negativeFillColor', bar.negativeFillColor ?? NEGATIVE_BAR_COLOR) +
      (border
        ? colorXml('negativeBorderColor', bar.negativeBorderColor ?? NEGATIVE_BAR_COLOR)
        : '') +
      colorXml('axisColor', bar.axisColor ?? AXIS_COLOR) +
      '</x14:dataBar>'
  );
  const plain = (threshold: DataBarThreshold, type: 'min' | 'max') =>
    (threshold.type.startsWith('auto') ? { type } : threshold) as ConditionalFormatThreshold;
  return ruleXml(
    sqref,
    `<cfRule type="dataBar" priority="${priority}">\n      ${dataBarXml(bar, plain(min, 'min'), plain(max, 'max'))}<extLst><ext uri="${RULE_LINK_URI}" xmlns:x14="${X14_NAMESPACE}"><x14:id>${id}</x14:id></ext></extLst>\n    </cfRule>`
  );
};

const iconSetRule = (
  icons: IconSetConditionalFormat,
  priority: number,
  sqref: string,
  sheet: FormatExtensionSheet
): string => {
  const thresholds = icons.thresholds ?? defaultThresholds(iconCount(icons.iconSet));
  addRule(
    sheet,
    sqref,
    `<x14:cfRule type="iconSet" priority="${priority}"`,
    `<x14:iconSet iconSet="${icons.iconSet}"${attribute('showValue', icons.showValue === false ? 0 : undefined)}${icons.reverse ? ' reverse="1"' : ''}${icons.icons ? ' custom="1"' : ''}>` +
      thresholds.map(threshold => x14Threshold(threshold, icons.range)).join('') +
      (icons.icons ?? [])
        .map(icon => `<x14:cfIcon iconSet="${icon.set}" iconId="${icon.index}"/>`)
        .join('') +
      '</x14:iconSet>'
  );
  return '';
};

const EXCEL_2010: ConditionalFormatExtension = {
  kind: 'excel2010',
  write: (format, priority, sqref, sheet) =>
    format.type === 'dataBar'
      ? dataBarRule(format, priority, sqref, sheet)
      : iconSetRule(format, priority, sqref, sheet),
};

const withExtension = <T extends DataBarConditionalFormat | IconSetConditionalFormat>(
  format: T
): T => (usesExcel2010(format) ? { ...format, extension: EXCEL_2010 } : format);

const checkThreshold = (
  threshold: DataBarThreshold,
  range: string,
  auto?: 'autoMin' | 'autoMax'
): void => {
  if (auto === undefined || threshold?.type !== auto) {
    thresholdXml(threshold as ConditionalFormatThreshold, range);
  }
};

const checkLength = (value: number | undefined, name: string, range: string): void => {
  if (value !== undefined && !(Number.isInteger(value) && value >= 0 && value <= 100)) {
    throw invalidInput(`${name} of the data bar at ${range} must be a whole number from 0 to 100`);
  }
};

const checkChoice = (value: string | undefined, choices: string[], name: string, range: string) => {
  if (value !== undefined && !choices.includes(value)) {
    throw invalidInput(`${name} of the data bar at ${range} must be ${choices.join(', ')}`);
  }
};

export const dataBar = (range: string, options: DataBarOptions = {}): DataBarConditionalFormat => {
  const sqref = normalizeSqref(range);
  const format: DataBarConditionalFormat = {
    type: 'dataBar',
    range: sqref,
    ...pick(options ?? {}, DATA_BAR_OPTIONS),
  };
  for (const name of COLOR_OPTIONS) {
    if (format[name] !== undefined) normalizeColor(format[name] as string);
  }
  if (format.negativeBorderColor !== undefined && format.borderColor === undefined) {
    throw invalidInput(`negativeBorderColor of the data bar at ${sqref} needs borderColor`);
  }
  checkThreshold(format.min ?? { type: 'min' }, sqref, 'autoMin');
  checkThreshold(format.max ?? { type: 'max' }, sqref, 'autoMax');
  checkLength(format.minLength, 'minLength', sqref);
  checkLength(format.maxLength, 'maxLength', sqref);
  if ((format.minLength ?? DEFAULT_MIN_LENGTH) > (format.maxLength ?? DEFAULT_MAX_LENGTH)) {
    throw invalidInput(
      `The data bar at ${sqref} needs minLength (default ${DEFAULT_MIN_LENGTH}) at most maxLength (default ${DEFAULT_MAX_LENGTH})`
    );
  }
  checkChoice(format.axisPosition, AXIS_POSITIONS, 'axisPosition', sqref);
  checkChoice(format.direction, DIRECTIONS, 'direction', sqref);
  return withExtension(format);
};

export const iconSet = (range: string, options: IconSetOptions): IconSetConditionalFormat => {
  const sqref = normalizeSqref(range);
  const format: IconSetConditionalFormat = {
    type: 'iconSet',
    range: sqref,
    ...(pick(options ?? ({} as IconSetOptions), ICON_SET_OPTIONS) as IconSetOptions),
  };
  const name = format.iconSet;
  if (!ICON_SET.test(name) && !EXCEL_2010_ICON_SET.test(name)) {
    throw invalidInput(`Unknown icon set "${name}" at ${sqref}`);
  }
  const count = iconCount(name);
  const thresholds = format.thresholds ?? defaultThresholds(count);
  if (thresholds.length !== count) {
    throw invalidInput(`Icon set ${name} at ${sqref} needs ${count} thresholds`);
  }
  thresholds.forEach(threshold => thresholdXml(threshold, sqref));
  if (format.icons !== undefined) {
    if (!Array.isArray(format.icons) || format.icons.length !== count) {
      throw invalidInput(`icons of the icon set at ${sqref} needs ${count} entries`);
    }
    const invalid = format.icons.find(icon => !isIcon(icon));
    if (invalid !== undefined) {
      throw invalidInput(
        `Icon ${JSON.stringify(invalid)} at ${sqref} must name an icon set, or NoIcons, and an index within it`
      );
    }
    format.icons = format.icons.map(icon => ({ set: icon.set, index: icon.index }));
  }
  if (format.thresholds) format.thresholds = format.thresholds.map(threshold => ({ ...threshold }));
  return withExtension(format);
};
