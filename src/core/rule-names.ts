import { invalidInput } from './errors';
import type { PivotSummarize, TableStyleElementName } from './types';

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

export const EXCEL_2010_ICON_SET = /^(?:3Stars|3Triangles|5Boxes)$/;

export const EXCEL_2010_OPTION = /^(?:gr|bo|ne|ax|di|au|3St|3Tri|5B|m\w+L|icons)/;

export const THRESHOLD_TYPE = /^(?:min|max|num|percent|percentile|formula)$/;

export const TOTALS_ROW_FUNCTION = /^(?:sum|average|count|countNums|max|min|stdDev|var)$/;

export const DEFAULT_TABLE_STYLE = 'TableStyleMedium2';

export const TABLE_STYLE_FLAGS = [
  'showFirstColumn',
  'showLastColumn',
  'showRowStripes',
  'showColumnStripes',
] as const;

export const BUILT_IN_TABLE_STYLE = /^TableStyle(?:Light|Medium|Dark)\d+$/i;

export const TABLE_STYLE_ELEMENTS: readonly TableStyleElementName[] = [
  'wholeTable',
  'headerRow',
  'totalRow',
  'firstColumn',
  'lastColumn',
  'firstRowStripe',
  'secondRowStripe',
  'firstColumnStripe',
  'secondColumnStripe',
  'firstHeaderCell',
  'lastHeaderCell',
  'firstTotalCell',
  'lastTotalCell',
];

export const TABLE_BORDER_SIDES = [
  'left',
  'right',
  'top',
  'bottom',
  'vertical',
  'horizontal',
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

export const PIVOT_SUMMARIZE_LABELS: Readonly<Record<PivotSummarize, string>> = {
  sum: 'Sum',
  count: 'Count',
  average: 'Average',
  max: 'Max',
  min: 'Min',
  product: 'Product',
  countNums: 'Count',
  stdDev: 'StdDev',
  stdDevp: 'StdDevp',
  var: 'Var',
  varp: 'Varp',
};

export const DEFAULT_PIVOT_STYLE = 'PivotStyleLight16';

const PIVOT_STYLE = /^PivotStyle(?:Light|Medium|Dark)([1-9]\d?)$/;
const PIVOT_STYLES_PER_GROUP = 28;

export const isPivotStyle = (style: unknown): boolean => {
  const match = PIVOT_STYLE.exec(String(style));
  return !!match && Number(match[1]) <= PIVOT_STYLES_PER_GROUP;
};

export const splitSheetReference = (
  reference: string
): { sheet: string; range: string } | undefined => {
  const bang = reference.lastIndexOf('!');
  const sheet = reference.slice(0, bang);
  if (bang < 1) return undefined;
  return {
    sheet: /^'.+'$/.test(sheet) ? sheet.slice(1, -1).replace(/''/g, "'") : sheet,
    range: reference.slice(bang + 1),
  };
};
