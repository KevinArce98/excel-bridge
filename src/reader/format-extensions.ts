import { EXCEL_2010_ICON_SET, ICON_SET, THRESHOLD_TYPE } from '../core/rule-names';
import {
  AXIS_COLOR,
  DEFAULT_MAX_LENGTH,
  DEFAULT_MIN_LENGTH,
  NEGATIVE_BAR_COLOR,
  iconCount,
  isIcon,
} from '../core/excel2010';
import type {
  ConditionalFormat,
  ConditionalFormatThreshold,
  DataBarConditionalFormat,
  DataBarThreshold,
  IconSetConditionalFormat,
  IconSetIcon,
  IconSetName,
} from '../core/types';
import { extractText, toArray } from './cells';
import type { ColorResolver } from './colors';
import { isFlag, isOff } from './sheet-parts';
import type { XmlTree } from './xml';

export interface ReadFormatExtensionsPart {
  readonly kind: 'readFormatExtensions';
  readonly read: (
    worksheet: XmlTree | undefined,
    parseRule: (rule: XmlTree, range: string) => ConditionalFormat | undefined,
    color: ColorResolver
  ) => ConditionalFormat[];
}

interface ExtensionRule {
  rule: XmlTree;
  range: string;
}

const thresholdOf = (cfvo: XmlTree | undefined): DataBarThreshold | undefined => {
  const type = cfvo?.type;
  if (/^(?:min|max|autoMin|autoMax)$/.test(type)) return { type };
  const raw = extractText(cfvo?.['xm:f']);
  if (!THRESHOLD_TYPE.test(type) || raw === '') return undefined;
  const number = Number(raw);
  return {
    type,
    value: type !== 'formula' && raw.trim() !== '' && Number.isFinite(number) ? number : raw,
  };
};

const differs = (color: string | undefined, fallback: string): color is string =>
  color !== undefined && color.toUpperCase() !== fallback;

const lengthOf = (value: unknown, fallback: number): number => {
  const length = Number(value);
  return value !== undefined && Number.isInteger(length) && length >= 0 && length <= 100
    ? length
    : fallback;
};

const dataBarOf = (
  rule: XmlTree,
  range: string,
  color: ColorResolver,
  base?: ConditionalFormat
): DataBarConditionalFormat | undefined => {
  const bar = rule['x14:dataBar'];
  const [min, max] = toArray(bar?.['x14:cfvo']).map(thresholdOf);
  const fill = base?.type === 'dataBar' ? base.color : color(bar?.['x14:fillColor']);
  if (!min || !max || !fill || min.type === 'autoMax' || max.type === 'autoMin') return undefined;
  const format: DataBarConditionalFormat = {
    type: 'dataBar',
    range,
    color: fill,
    ...(min.type === 'min' ? {} : { min }),
    ...(max.type === 'max' ? {} : { max }),
  };
  if (isOff(bar.showValue) || (base?.type === 'dataBar' && base.showValue === false)) {
    format.showValue = false;
  }
  if (isOff(bar.gradient)) format.gradient = false;
  const border = isFlag(bar.border) ? (color(bar['x14:borderColor']) ?? fill) : undefined;
  if (border) format.borderColor = border;
  const negativeFill = isFlag(bar.negativeBarColorSameAsPositive)
    ? fill
    : color(bar['x14:negativeFillColor']);
  if (differs(negativeFill, NEGATIVE_BAR_COLOR)) format.negativeFillColor = negativeFill;
  const negativeBorder = isOff(bar.negativeBarBorderColorSameAsPositive)
    ? color(bar['x14:negativeBorderColor'])
    : border;
  if (border && differs(negativeBorder, NEGATIVE_BAR_COLOR)) {
    format.negativeBorderColor = negativeBorder;
  }
  const axis = color(bar['x14:axisColor']);
  if (differs(axis, AXIS_COLOR)) format.axisColor = axis;
  if (bar.axisPosition === 'middle' || bar.axisPosition === 'none') {
    format.axisPosition = bar.axisPosition;
  }
  if (bar.direction === 'leftToRight' || bar.direction === 'rightToLeft') {
    format.direction = bar.direction;
  }
  const minLength = lengthOf(bar.minLength, DEFAULT_MIN_LENGTH);
  const maxLength = lengthOf(bar.maxLength, DEFAULT_MAX_LENGTH);
  if (minLength <= maxLength) {
    if (minLength !== DEFAULT_MIN_LENGTH) format.minLength = minLength;
    if (maxLength !== DEFAULT_MAX_LENGTH) format.maxLength = maxLength;
  }
  return format;
};

const iconSetOf = (rule: XmlTree, range: string): IconSetConditionalFormat | undefined => {
  const set = rule['x14:iconSet'];
  const name = String(set?.iconSet ?? '3TrafficLights1');
  if (!ICON_SET.test(name) && !EXCEL_2010_ICON_SET.test(name)) return undefined;
  const count = iconCount(name);
  const thresholds = toArray(set?.['x14:cfvo']).map(thresholdOf);
  if (
    thresholds.length !== count ||
    !thresholds.every(item => item && !item.type.startsWith('auto'))
  ) {
    return undefined;
  }
  const format: IconSetConditionalFormat = {
    type: 'iconSet',
    range,
    iconSet: name as IconSetName,
    thresholds: thresholds as ConditionalFormatThreshold[],
    ...(isFlag(set.reverse) ? { reverse: true } : {}),
    ...(isOff(set.showValue) ? { showValue: false } : {}),
  };
  if (isFlag(set.custom)) {
    const icons = toArray(set['x14:cfIcon']).map((icon: XmlTree): IconSetIcon => ({
      set: String(icon?.iconSet) as IconSetIcon['set'],
      index: Number(icon?.iconId),
    }));
    if (icons.length !== count || !icons.every(isIcon)) return undefined;
    format.icons = icons;
  }
  return format;
};

const extensionFormat = (
  { rule, range }: ExtensionRule,
  color: ColorResolver,
  base?: ConditionalFormat
): ConditionalFormat | undefined =>
  rule?.type === 'dataBar'
    ? dataBarOf(rule, range, color, base)
    : rule?.type === 'iconSet'
      ? iconSetOf(rule, range)
      : undefined;

const extensionRules = (worksheet: XmlTree | undefined): ExtensionRule[] =>
  toArray(worksheet?.extLst?.ext).flatMap((ext: XmlTree) =>
    toArray(ext?.['x14:conditionalFormattings']?.['x14:conditionalFormatting']).flatMap(
      (block: XmlTree) => {
        const range = extractText(block?.['xm:sqref']).trim();
        return range ? toArray(block['x14:cfRule']).map((rule: XmlTree) => ({ rule, range })) : [];
      }
    )
  );

export const modeledExtensionRules = (
  block: XmlTree | undefined,
  color: ColorResolver
): boolean[] => {
  const range = extractText(block?.['xm:sqref']).trim();
  return toArray(block?.['x14:cfRule']).map(
    (rule: XmlTree) => range !== '' && extensionFormat({ rule, range }, color) !== undefined
  );
};

const linkOf = (rule: XmlTree): string | undefined =>
  toArray(rule?.extLst?.ext)
    .map((ext: XmlTree) => extractText(ext?.['x14:id']))
    .find(Boolean);

const readSheetFormats: ReadFormatExtensionsPart['read'] = (worksheet, parseRule, color) => {
  const extensions = extensionRules(worksheet);
  const byId = new Map(extensions.map(entry => [String(entry.rule?.id), entry]));
  const linked = new Set<ExtensionRule>();
  const formats: Array<[ConditionalFormat, number]> = [];

  for (const block of toArray(worksheet?.conditionalFormatting)) {
    const range = block?.sqref !== undefined ? String(block.sqref) : '';
    if (!range) continue;
    for (const rule of toArray(block?.cfRule)) {
      let format = parseRule(rule, range);
      const id = linkOf(rule);
      const extension = id === undefined ? undefined : byId.get(id);
      if (extension) {
        linked.add(extension);
        format = extensionFormat({ rule: extension.rule, range }, color, format) ?? format;
      }
      if (format) formats.push([format, Number(rule?.priority)]);
    }
  }

  for (const extension of extensions) {
    if (linked.has(extension)) continue;
    const format = extensionFormat(extension, color);
    if (!format) continue;
    const priority = Number(extension.rule.priority);
    const at = formats.findIndex(([, other]) => other > priority);
    formats.splice(at < 0 ? formats.length : at, 0, [format, priority]);
  }
  return formats.map(([format]) => format);
};

export const readFormatExtensions = (): ReadFormatExtensionsPart => ({
  kind: 'readFormatExtensions',
  read: readSheetFormats,
});
