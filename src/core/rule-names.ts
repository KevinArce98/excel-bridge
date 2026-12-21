import { invalidInput } from './errors';

export const RULE_OPERATORS: ReadonlySet<string> = new Set([
  'between',
  'notBetween',
  'equal',
  'notEqual',
  'greaterThan',
  'lessThan',
  'greaterThanOrEqual',
  'lessThanOrEqual',
]);

export const VALIDATION_TYPES: ReadonlySet<string> = new Set([
  'list',
  'whole',
  'decimal',
  'textLength',
  'date',
  'time',
  'custom',
]);

export const ICON_SET =
  /^(?:3(?:Arrows(?:Gray)?|Flags|TrafficLights[12]|Signs|Symbols2?)|4(?:Arrows(?:Gray)?|RedToBlack|Rating|TrafficLights)|5(?:Arrows(?:Gray)?|Rating|Quarters))$/;

export const THRESHOLD_TYPE = /^(?:min|max|num|percent|percentile|formula)$/;

export const TOTALS_ROW_FUNCTION = /^(?:sum|average|count|countNums|max|min|stdDev|var)$/;

export const DEFAULT_TABLE_STYLE = 'TableStyleMedium2';

export const TABLE_STYLE_FLAGS = [
  'showFirstColumn',
  'showLastColumn',
  'showRowStripes',
  'showColumnStripes',
] as const;

const TABLE_STYLE = /^TableStyle(Light|Medium|Dark)([1-9]\d?)$/;
const TABLE_STYLE_COUNTS: Record<string, number> = { Light: 21, Medium: 28, Dark: 11 };

export const isTableStyle = (style: unknown): boolean => {
  const match = TABLE_STYLE.exec(String(style));
  return !!match && Number(match[2]) <= TABLE_STYLE_COUNTS[match[1]];
};

export const checkName = <T extends string>(
  names: ReadonlySet<string>,
  name: T,
  range: string
): T => {
  if (!names.has(name)) throw invalidInput(`Unknown rule type or operator "${name}" at ${range}`);
  return name;
};
