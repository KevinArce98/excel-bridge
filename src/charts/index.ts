import { invalidInput } from '../core/errors';
import { formatRange, parseRange, quoteSheetName } from '../core/cell-ref';
import type { CellRange } from '../core/cell-ref';
import { escapeXml, escapeXmlAttr } from '../core/xml-escape';
import { XML_NS } from '../core/constants';
import { normalizeColor } from '../core/style-manager';
import { checkNumber } from '../core/sheet-setup';
import { dateToExcelSerial } from '../core/date-utils';
import { isRichText, splitCell } from '../core/cells';
import {
  DRAWINGML_NS,
  anchorElement,
  drawingPackage,
  extentOf,
  nextNumber,
} from '../core/drawings';
import type {
  AnchorPoint,
  AttachmentSheet,
  DrawingTarget,
  PackageCounters,
  SheetChart,
} from '../core/drawings';
import type {
  CellValue,
  ChartAxis,
  ChartDataLabels,
  ChartLegendPosition,
  ChartOptions,
  ChartSeries,
  ChartType,
} from '../core/types';
import type { ParsedChart } from '../reader/charts';

export type { SheetChart } from '../core/drawings';

type GroupType = ChartType;

interface CellReference {
  sheet?: string;
  range: CellRange;
}

interface PreparedSeries {
  name?: string;
  nameReference?: CellReference;
  nameResult?: string;
  values: CellReference;
  categories?: CellReference;
  color?: string;
  type: GroupType;
  secondary: boolean;
}

interface PreparedChart {
  type: ChartType;
  series: PreparedSeries[];
  title?: string;
  legend: ChartLegendPosition | false;
  stacked?: true | 'percent';
  xAxis?: ChartAxis;
  yAxis?: ChartAxis;
  secondaryYAxis?: ChartAxis;
  dataLabels?: ChartDataLabels;
  pointColors?: string[];
  gapWidth: number;
  holeSize: number;
  markers: boolean;
  lines: boolean;
  smooth: boolean;
}

export interface FramePlacement {
  from: AnchorPoint;
  to?: AnchorPoint;
  width?: number;
  height?: number;
  name?: string;
  description?: string;
}

interface ResolvedReference {
  formula: string;
  cells?: CellValue[];
}

interface SheetLookup {
  own: string;
  find: (name: string) => AttachmentSheet | undefined;
  strict: boolean;
}

const C_NS = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const CHART_RELATIONSHIP =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart';
const CHART_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';

const CHART_TYPES: readonly ChartType[] = [
  'column',
  'bar',
  'line',
  'area',
  'pie',
  'doughnut',
  'scatter',
];
const COMBO_TYPES: readonly GroupType[] = ['column', 'line', 'area'];
const STACKABLE: readonly ChartType[] = ['column', 'bar', 'line', 'area'];
const ROUND_TYPES: readonly ChartType[] = ['pie', 'doughnut'];
const LEGEND_POSITIONS: Record<ChartLegendPosition, string> = {
  top: 't',
  bottom: 'b',
  left: 'l',
  right: 'r',
  topRight: 'tr',
};
const AXIS_IDS = [500000001, 500000002, 500000003, 500000004] as const;
const DEFAULT_SIZE = { width: 480, height: 288 } as const;
const MAX_PIXELS = 32767;
const MAX_SERIES = 255;
const SHEET_QUALIFIED = /^(?:'((?:[^']|'')+)'|([^'!]+))!(.+)$/;
const PLAIN_SHEET_NAME = /^[A-Za-z_][A-Za-z0-9_.]*$/;
const CELL_LIKE_NAME = /^(?:[A-Za-z]{1,3}\d+|[Rr]\d*[Cc]\d*|TRUE|FALSE)$/i;

const isRound = (type: ChartType): boolean => ROUND_TYPES.includes(type);

const describe = (label: string, text: unknown) =>
  invalidInput(`${label} "${String(text)}" must be a cell range such as 'Data!$B$2:$B$10'`);

const parseReference = (text: unknown, label: string): CellReference => {
  if (typeof text !== 'string') throw describe(label, text);
  const trimmed = text.trim().replace(/^=/, '');
  const qualified = SHEET_QUALIFIED.exec(trimmed);
  const sheet = qualified ? (qualified[1]?.replace(/''/g, "'") ?? qualified[2].trim()) : undefined;
  try {
    return { sheet, range: parseRange(qualified ? qualified[3] : trimmed) };
  } catch {
    throw describe(label, text);
  }
};

const parseLine = (text: unknown, label: string): CellReference => {
  const reference = parseReference(text, label);
  const { start, end } = reference.range;
  if (start.row !== end.row && start.col !== end.col) {
    throw invalidInput(`${label} "${String(text)}" must be one row or one column`);
  }
  return reference;
};

const cellsOf = ({ start, end }: CellRange): Array<[number, number]> => {
  const cells: Array<[number, number]> = [];
  for (let row = start.row; row <= end.row; row++) {
    for (let col = start.col; col <= end.col; col++) cells.push([row, col]);
  }
  return cells;
};

const sheetPrefix = (name: string): string =>
  PLAIN_SHEET_NAME.test(name) && !CELL_LIKE_NAME.test(name) ? name : quoteSheetName(name);

const rgbOf = (color: unknown, label: string): string => {
  if (typeof color !== 'string') throw invalidInput(`${label} must be a colour such as '#4472C4'`);
  return normalizeColor(color).slice(2);
};

const checkBoolean = (value: unknown, label: string): boolean | undefined => {
  if (value !== undefined && typeof value !== 'boolean') {
    throw invalidInput(`${label} must be true or false`);
  }
  return value;
};

const checkText = (value: unknown, label: string): string | undefined => {
  if (value !== undefined && typeof value !== 'string') {
    throw invalidInput(`${label} must be a string`);
  }
  return value;
};

const checkAxis = (
  axis: ChartAxis | undefined,
  label: string,
  allowed: boolean,
  hasScale: boolean
): ChartAxis | undefined => {
  if (axis === undefined) return undefined;
  if (!allowed) throw invalidInput(`This chart has no ${label}`);
  if (typeof axis !== 'object' || axis === null) throw invalidInput(`${label} must be an object`);
  checkText(axis.title, `${label} title`);
  checkBoolean(axis.gridlines, `${label} gridlines`);
  if (
    axis.numberFormat !== undefined &&
    (typeof axis.numberFormat !== 'string' || axis.numberFormat === '')
  ) {
    throw invalidInput(`${label} numberFormat must be a format code such as '0.0%'`);
  }
  for (const bound of ['min', 'max'] as const) {
    if (axis[bound] === undefined) continue;
    if (!hasScale) throw invalidInput(`${label} has categories, so it takes no ${bound}`);
    checkNumber(`${label} ${bound}`, axis[bound], -Number.MAX_VALUE, Number.MAX_VALUE, false);
  }
  if (axis.min !== undefined && axis.max !== undefined && axis.min >= axis.max) {
    throw invalidInput(`${label} min ${axis.min} must be below max ${axis.max}`);
  }
  return axis;
};

const checkDataLabels = (
  labels: ChartDataLabels | undefined,
  type: ChartType
): ChartDataLabels | undefined => {
  if (labels === undefined) return undefined;
  if (typeof labels !== 'object' || labels === null) {
    throw invalidInput('dataLabels must be an object such as { value: true }');
  }
  for (const flag of ['value', 'percent', 'category', 'seriesName'] as const) {
    checkBoolean(labels[flag], `dataLabels.${flag}`);
  }
  if (labels.percent && !isRound(type)) {
    throw invalidInput('Percentage data labels need a pie or doughnut chart');
  }
  return labels;
};

const seriesFromData = (
  data: unknown,
  seriesBy: ChartOptions['seriesBy']
): Array<Omit<PreparedSeries, 'type' | 'secondary'>> => {
  const { sheet, range } = parseReference(data, 'data');
  const { start, end } = range;
  if (end.row === start.row || end.col === start.col) {
    throw invalidInput(
      `data "${String(data)}" needs a header row and a category column, so at least two rows and two columns`
    );
  }
  if (seriesBy !== undefined && seriesBy !== 'columns' && seriesBy !== 'rows') {
    throw invalidInput(`seriesBy must be 'columns' or 'rows', not "${String(seriesBy)}"`);
  }
  const byRow = seriesBy === 'rows';
  const area = (startRow: number, startCol: number, endRow: number, endCol: number) => ({
    sheet,
    range: { start: { row: startRow, col: startCol }, end: { row: endRow, col: endCol } },
  });
  const categories = byRow
    ? area(start.row, start.col + 1, start.row, end.col)
    : area(start.row + 1, start.col, end.row, start.col);
  const first = byRow ? start.row + 1 : start.col + 1;
  const last = byRow ? end.row : end.col;
  const series = [];
  for (let line = first; line <= last; line++) {
    series.push({
      nameReference: byRow
        ? area(line, start.col, line, start.col)
        : area(start.row, line, start.row, line),
      values: byRow
        ? area(line, start.col + 1, line, end.col)
        : area(start.row + 1, line, end.row, line),
      categories,
    });
  }
  return series;
};

const prepareSeries = (
  entry: ChartSeries,
  index: number,
  type: ChartType,
  colors: string[] | undefined
): PreparedSeries => {
  const label = `Series ${index + 1}`;
  if (typeof entry !== 'object' || entry === null) {
    throw invalidInput(`${label} must be an object with values`);
  }
  const { name } = entry;
  const named =
    name === undefined || typeof name === 'string'
      ? { name }
      : typeof name === 'object' && name !== null
        ? {
            nameReference: parseReference(name.formula, `${label} name`),
            nameResult: checkText(name.result, `${label} name result`),
          }
        : undefined;
  if (!named) throw invalidInput(`${label} name must be text or { formula }`);
  if (entry.type !== undefined) {
    if (!COMBO_TYPES.includes(type)) {
      throw invalidInput(
        `A ${type} chart cannot mix series types; type works on column, line and area charts`
      );
    }
    if (!COMBO_TYPES.includes(entry.type)) {
      throw invalidInput(
        `${label} type must be 'column', 'line' or 'area', not "${String(entry.type)}"`
      );
    }
  }
  const secondary = checkBoolean(entry.secondaryAxis, `${label} secondaryAxis`) ?? false;
  if (secondary && !STACKABLE.includes(type)) {
    throw invalidInput(`A ${type} chart has no secondary axis`);
  }
  const color = entry.color ?? (isRound(type) ? undefined : colors?.[index]);
  return {
    ...named,
    values: parseLine(entry.values, `${label} values`),
    ...(entry.categories === undefined
      ? {}
      : { categories: parseLine(entry.categories, `${label} categories`) }),
    ...(color === undefined ? {} : { color: rgbOf(color, `${label} color`) }),
    type: entry.type ?? type,
    secondary,
  };
};

const prepareChart = (options: ChartOptions): PreparedChart => {
  if (typeof options !== 'object' || options === null) {
    throw invalidInput('chart() needs options such as { type, series }');
  }
  const { type } = options;
  if (!CHART_TYPES.includes(type)) {
    throw invalidInput(`Unknown chart type "${String(type)}": use ${CHART_TYPES.join(', ')}`);
  }
  if (options.colors !== undefined && !Array.isArray(options.colors)) {
    throw invalidInput('colors must be an array of colours');
  }
  const colors = options.colors?.map((color, index) => rgbOf(color, `colors[${index}]`));
  if (options.series !== undefined && options.data !== undefined) {
    throw invalidInput('Pass series or data to chart(), not both');
  }
  if (options.series !== undefined && !Array.isArray(options.series)) {
    throw invalidInput('series must be an array');
  }
  const series =
    options.data !== undefined
      ? seriesFromData(options.data, options.seriesBy).map((entry, index) => ({
          ...entry,
          ...(colors?.[index] && !isRound(type) ? { color: colors[index] } : {}),
          type,
          secondary: false,
        }))
      : (options.series ?? []).map((entry, index) =>
          prepareSeries(entry, index, type, options.colors)
        );
  if (series.length === 0) throw invalidInput('A chart needs at least one series, or data');
  if (series.length > MAX_SERIES) {
    throw invalidInput(`A chart takes at most ${MAX_SERIES} series, not ${series.length}`);
  }
  if (type === 'pie' && series.length > 1) {
    throw invalidInput(`A pie chart shows one series, not ${series.length}`);
  }
  if (series.every(entry => entry.secondary)) {
    throw invalidInput('At least one series must stay on the primary axis');
  }
  const hasSecondary = series.some(entry => entry.secondary);
  const hasLine = series.some(entry => entry.type === 'line');
  const stacked = options.stacked;
  if (stacked !== undefined && stacked !== false) {
    if (stacked !== true && stacked !== 'percent') {
      throw invalidInput(`stacked must be true, false or 'percent', not "${String(stacked)}"`);
    }
    if (!STACKABLE.includes(type)) throw invalidInput(`A ${type} chart cannot be stacked`);
  }
  const legend = options.legend ?? 'bottom';
  if (legend !== false && !Object.hasOwn(LEGEND_POSITIONS, legend)) {
    throw invalidInput(
      `legend must be false or one of ${Object.keys(LEGEND_POSITIONS).join(', ')}, not "${String(legend)}"`
    );
  }
  const hasAxes = !isRound(type);
  const optionFor = <T>(value: T | undefined, label: string, allowed: boolean): T | undefined => {
    if (value !== undefined && !allowed)
      throw invalidInput(`${label} does not apply to a ${type} chart`);
    return value;
  };
  const gapWidth =
    optionFor(
      options.gapWidth,
      'gapWidth',
      type === 'column' || type === 'bar' || series.some(entry => entry.type === 'column')
    ) ?? 150;
  const holeSize = optionFor(options.holeSize, 'holeSize', type === 'doughnut') ?? 50;
  const markers =
    checkBoolean(optionFor(options.markers, 'markers', type === 'scatter' || hasLine), 'markers') ??
    type === 'scatter';
  const lines =
    checkBoolean(optionFor(options.lines, 'lines', type === 'scatter'), 'lines') ?? false;
  if (type === 'scatter' && !markers && !lines) {
    throw invalidInput('A scatter chart needs markers or lines');
  }
  return {
    type,
    series,
    title: checkText(options.title, 'title'),
    legend,
    ...(stacked ? { stacked } : {}),
    xAxis: checkAxis(options.xAxis, 'xAxis', hasAxes, type === 'scatter'),
    yAxis: checkAxis(options.yAxis, 'yAxis', hasAxes, true),
    secondaryYAxis: checkAxis(options.secondaryYAxis, 'secondaryYAxis', hasSecondary, true),
    dataLabels: checkDataLabels(options.dataLabels, type),
    pointColors: isRound(type) ? colors : undefined,
    gapWidth: checkNumber('gapWidth', gapWidth, 0, 500),
    holeSize: checkNumber('holeSize', holeSize, 10, 90),
    markers,
    lines,
    smooth:
      checkBoolean(optionFor(options.smooth, 'smooth', type === 'scatter' || hasLine), 'smooth') ??
      false,
  };
};

const pad = (value: number): string => String(value).padStart(2, '0');

const textOf = (cell: CellValue): string | undefined => {
  const { value } = splitCell(cell);
  if (value === null || value === undefined) return undefined;
  if (value instanceof Date) {
    return Number.isNaN(value.getTime())
      ? undefined
      : `${value.getFullYear()}-${pad(value.getMonth() + 1)}-${pad(value.getDate())}`;
  }
  if (isRichText(value)) return value.richText.map(run => run.text).join('');
  if (typeof value === 'object') return value.error;
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  return String(value);
};

const numberOf = (cell: CellValue): number | undefined => {
  const { value } = splitCell(cell);
  if (typeof value === 'number') return Number.isFinite(value) ? value : undefined;
  if (value instanceof Date && !Number.isNaN(value.getTime())) return dateToExcelSerial(value);
  return undefined;
};

const resolve = (reference: CellReference, lookup: SheetLookup): ResolvedReference => {
  const sheet = reference.sheet ?? lookup.own;
  const source = lookup.find(sheet);
  if (!source && lookup.strict) {
    throw invalidInput(`A chart series points at sheet "${sheet}", which is not in the workbook`);
  }
  const data = source?.data;
  return {
    formula: `${sheetPrefix(sheet)}!${formatRange(reference.range, true)}`,
    ...(data ? { cells: cellsOf(reference.range).map(([row, col]) => data[row]?.[col]) } : {}),
  };
};

const points = <T>(values: Array<T | undefined>, write: (value: T) => string): string =>
  `<c:ptCount val="${values.length}"/>${values
    .map((value, index) =>
      value === undefined ? '' : `<c:pt idx="${index}"><c:v>${write(value)}</c:v></c:pt>`
    )
    .join('')}`;

const strRef = ({ formula, cells }: ResolvedReference): string =>
  `<c:strRef><c:f>${escapeXml(formula)}</c:f>${cells ? `<c:strCache>${points(cells.map(textOf), escapeXml)}</c:strCache>` : ''}</c:strRef>`;

const numRef = ({ formula, cells }: ResolvedReference): string =>
  `<c:numRef><c:f>${escapeXml(formula)}</c:f>${cells ? `<c:numCache><c:formatCode>General</c:formatCode>${points(cells.map(numberOf), String)}</c:numCache>` : ''}</c:numRef>`;

const flag = (name: string, on: unknown): string => `<c:${name} val="${on ? 1 : 0}"/>`;

const solidFill = (rgb: string): string => `<a:solidFill><a:srgbClr val="${rgb}"/></a:solidFill>`;

const lineFill = (fill: string): string => `<a:ln w="28575" cap="rnd">${fill}<a:round/></a:ln>`;

const richText = (text: string, size: number, vertical: boolean): string =>
  `<c:tx><c:rich><a:bodyPr${vertical ? ' rot="-5400000" vert="horz"' : ''}/><a:lstStyle/>${text
    .split('\n')
    .map(
      line =>
        `<a:p><a:pPr><a:defRPr sz="${size}" b="0"/></a:pPr><a:r><a:rPr lang="en-US" sz="${size}" b="0"/><a:t>${escapeXml(line)}</a:t></a:r></a:p>`
    )
    .join('')}</c:rich></c:tx>`;

const titleXml = (text: string, size: number, vertical = false): string =>
  `<c:title>${richText(text, size, vertical)}<c:overlay val="0"/></c:title>`;

const dataLabelsXml = (labels: ChartDataLabels | undefined): string =>
  labels && (labels.value || labels.percent || labels.category || labels.seriesName)
    ? `<c:dLbls>${flag('showLegendKey', false)}${flag('showVal', labels.value)}${flag('showCatName', labels.category)}${flag('showSerName', labels.seriesName)}${flag('showPercent', labels.percent)}${flag('showBubbleSize', false)}</c:dLbls>`
    : '';

const markerXml = (chart: PreparedChart, color: string | undefined): string =>
  !chart.markers
    ? '<c:marker><c:symbol val="none"/></c:marker>'
    : color
      ? `<c:marker><c:symbol val="circle"/><c:size val="5"/><c:spPr>${solidFill(color)}<a:ln w="9525">${solidFill(color)}</a:ln></c:spPr></c:marker>`
      : '';

const shapeXml = (series: PreparedSeries, chart: PreparedChart): string => {
  const { color, type } = series;
  if (type === 'scatter') {
    if (!chart.lines) return `<c:spPr>${lineFill('<a:noFill/>')}</c:spPr>`;
    return color ? `<c:spPr>${lineFill(solidFill(color))}</c:spPr>` : '';
  }
  if (!color) return '';
  return type === 'line'
    ? `<c:spPr>${lineFill(solidFill(color))}</c:spPr>`
    : `<c:spPr>${solidFill(color)}</c:spPr>`;
};

const seriesXml = (
  series: PreparedSeries,
  index: number,
  chart: PreparedChart,
  lookup: SheetLookup
): string => {
  const { type } = series;
  const name = series.nameReference
    ? `<c:tx>${strRefWithFallback(resolve(series.nameReference, lookup), series.nameResult)}</c:tx>`
    : series.name !== undefined
      ? `<c:tx><c:v>${escapeXml(series.name)}</c:v></c:tx>`
      : '';
  const values = resolve(series.values, lookup);
  const categories = series.categories && resolve(series.categories, lookup);
  const head = `<c:idx val="${index}"/><c:order val="${index}"/>${name}${shapeXml(series, chart)}`;
  const labels = dataLabelsXml(chart.dataLabels);
  const smooth = flag('smooth', chart.smooth);
  switch (type) {
    case 'scatter':
      return `<c:ser>${head}${markerXml(chart, series.color)}${labels}${categories ? `<c:xVal>${numRef(categories)}</c:xVal>` : ''}<c:yVal>${numRef(values)}</c:yVal>${smooth}</c:ser>`;
    case 'line':
      return `<c:ser>${head}${markerXml(chart, series.color)}${labels}${categories ? `<c:cat>${strRef(categories)}</c:cat>` : ''}<c:val>${numRef(values)}</c:val>${smooth}</c:ser>`;
    default: {
      const pointColors = (chart.pointColors ?? [])
        .map(
          (color, point) =>
            `<c:dPt><c:idx val="${point}"/><c:bubble3D val="0"/><c:spPr>${solidFill(color)}</c:spPr></c:dPt>`
        )
        .join('');
      const negative = type === 'column' || type === 'bar' ? '<c:invertIfNegative val="0"/>' : '';
      return `<c:ser>${head}${negative}${pointColors}${labels}${categories ? `<c:cat>${strRef(categories)}</c:cat>` : ''}<c:val>${numRef(values)}</c:val></c:ser>`;
    }
  }
};

const strRefWithFallback = (reference: ResolvedReference, result: string | undefined): string =>
  strRef(
    reference.cells?.some(cell => textOf(cell) !== undefined) || result === undefined
      ? reference
      : { ...reference, cells: [result] }
  );

interface ChartGroup {
  type: GroupType;
  secondary: boolean;
  members: Array<[PreparedSeries, number]>;
}

const groupsOf = (chart: PreparedChart): ChartGroup[] => {
  const groups: ChartGroup[] = [];
  chart.series.forEach((series, index) => {
    let group = groups.find(
      entry => entry.type === series.type && entry.secondary === series.secondary
    );
    if (!group) {
      group = { type: series.type, secondary: series.secondary, members: [] };
      groups.push(group);
    }
    group.members.push([series, index]);
  });
  return groups.sort((first, second) => Number(first.secondary) - Number(second.secondary));
};

const groupingOf = (group: ChartGroup, chart: PreparedChart, plain: string): string => {
  const stacked = group.type === chart.type ? chart.stacked : undefined;
  return stacked === 'percent' ? 'percentStacked' : stacked ? 'stacked' : plain;
};

const groupXml = (group: ChartGroup, chart: PreparedChart, lookup: SheetLookup): string => {
  const series = group.members
    .map(([entry, index]) => seriesXml(entry, index, chart, lookup))
    .join('');
  const [category, value] = group.secondary ? AXIS_IDS.slice(2) : AXIS_IDS;
  const axes = `<c:axId val="${category}"/><c:axId val="${value}"/>`;
  switch (group.type) {
    case 'column':
    case 'bar': {
      const grouping = groupingOf(group, chart, 'clustered');
      return `<c:barChart><c:barDir val="${group.type === 'bar' ? 'bar' : 'col'}"/><c:grouping val="${grouping}"/><c:varyColors val="0"/>${series}<c:gapWidth val="${chart.gapWidth}"/>${grouping === 'clustered' ? '' : '<c:overlap val="100"/>'}${axes}</c:barChart>`;
    }
    case 'line':
      return `<c:lineChart><c:grouping val="${groupingOf(group, chart, 'standard')}"/><c:varyColors val="0"/>${series}<c:marker val="1"/>${axes}</c:lineChart>`;
    case 'area':
      return `<c:areaChart><c:grouping val="${groupingOf(group, chart, 'standard')}"/><c:varyColors val="0"/>${series}${axes}</c:areaChart>`;
    case 'pie':
      return `<c:pieChart><c:varyColors val="1"/>${series}<c:firstSliceAng val="0"/></c:pieChart>`;
    case 'doughnut':
      return `<c:doughnutChart><c:varyColors val="1"/>${series}<c:firstSliceAng val="0"/><c:holeSize val="${chart.holeSize}"/></c:doughnutChart>`;
    default:
      return `<c:scatterChart><c:scatterStyle val="${chart.smooth ? 'smoothMarker' : 'lineMarker'}"/><c:varyColors val="0"/>${series}${axes}</c:scatterChart>`;
  }
};

interface AxisSettings {
  tag: 'catAx' | 'valAx';
  id: number;
  cross: number;
  position: 'b' | 'l' | 'r' | 't';
  axis?: ChartAxis;
  gridlines?: boolean;
  deleted?: boolean;
  crosses?: 'autoZero' | 'max';
  crossBetween?: 'between' | 'midCat';
  format?: string;
}

const axisXml = ({
  tag,
  id,
  cross,
  position,
  axis = {},
  gridlines = false,
  deleted = false,
  crosses = 'autoZero',
  crossBetween = 'between',
  format = 'General',
}: AxisSettings): string => {
  const scaling = `${axis.max === undefined ? '' : `<c:max val="${axis.max}"/>`}${axis.min === undefined ? '' : `<c:min val="${axis.min}"/>`}`;
  const title =
    axis.title === undefined
      ? ''
      : titleXml(axis.title, 1000, position === 'l' || position === 'r');
  const numberFormat = axis.numberFormat ?? format;
  const tail =
    tag === 'catAx'
      ? '<c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/>'
      : `<c:crossBetween val="${crossBetween}"/>`;
  return `<c:${tag}><c:axId val="${id}"/><c:scaling><c:orientation val="minMax"/>${scaling}</c:scaling>${flag('delete', deleted)}<c:axPos val="${position}"/>${(axis.gridlines ?? gridlines) ? '<c:majorGridlines/>' : ''}${title}<c:numFmt formatCode="${escapeXmlAttr(numberFormat)}" sourceLinked="${axis.numberFormat === undefined ? 1 : 0}"/><c:majorTickMark val="${deleted ? 'none' : 'out'}"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="${cross}"/><c:crosses val="${crosses}"/>${tail}</c:${tag}>`;
};

const axesXml = (chart: PreparedChart, groups: ChartGroup[]): string => {
  if (isRound(chart.type)) return '';
  const [categoryId, valueId, secondaryCategoryId, secondaryValueId] = AXIS_IDS;
  if (chart.type === 'scatter') {
    return (
      axisXml({
        tag: 'valAx',
        id: categoryId,
        cross: valueId,
        position: 'b',
        axis: chart.xAxis,
        crossBetween: 'midCat',
      }) +
      axisXml({
        tag: 'valAx',
        id: valueId,
        cross: categoryId,
        position: 'l',
        axis: chart.yAxis,
        gridlines: true,
        crossBetween: 'midCat',
      })
    );
  }
  const horizontal = chart.type === 'bar';
  const crossBetween =
    groups.some(group => group.type === 'area') && !groups.some(group => group.type === 'column')
      ? 'midCat'
      : 'between';
  const percent = chart.stacked === 'percent' ? '0%' : 'General';
  const primary =
    axisXml({
      tag: 'catAx',
      id: categoryId,
      cross: valueId,
      position: horizontal ? 'l' : 'b',
      axis: chart.xAxis,
    }) +
    axisXml({
      tag: 'valAx',
      id: valueId,
      cross: categoryId,
      position: horizontal ? 'b' : 'l',
      axis: chart.yAxis,
      gridlines: true,
      crossBetween,
      format: percent,
    });
  if (!groups.some(group => group.secondary)) return primary;
  return (
    primary +
    axisXml({
      tag: 'valAx',
      id: secondaryValueId,
      cross: secondaryCategoryId,
      position: horizontal ? 't' : 'r',
      axis: chart.secondaryYAxis,
      crosses: 'max',
      crossBetween,
    }) +
    axisXml({
      tag: 'catAx',
      id: secondaryCategoryId,
      cross: secondaryValueId,
      position: horizontal ? 'l' : 'b',
      deleted: true,
    })
  );
};

const chartXml = (chart: PreparedChart, lookup: SheetLookup): string => {
  const groups = groupsOf(chart);
  const legend =
    chart.legend === false
      ? ''
      : `<c:legend><c:legendPos val="${LEGEND_POSITIONS[chart.legend]}"/><c:overlay val="0"/></c:legend>`;
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="${C_NS}" xmlns:a="${DRAWINGML_NS}" xmlns:r="${XML_NS.relationships}"><c:roundedCorners val="0"/><c:chart>${chart.title === undefined ? '' : titleXml(chart.title, 1400)}${flag('autoTitleDeleted', chart.title === undefined)}<c:plotArea><c:layout/>${groups
    .map(group => groupXml(group, chart, lookup))
    .join(
      ''
    )}${axesXml(chart, groups)}</c:plotArea>${legend}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>`;
};

const sheetLookup = (
  counters: PackageCounters,
  sheet: AttachmentSheet,
  strict: boolean
): SheetLookup => {
  const sheets = counters.sheets ?? [sheet];
  const nameOf = (entry: AttachmentSheet, index: number) =>
    entry.options?.name || `Sheet${index + 1}`;
  return {
    own: nameOf(sheet, Math.max(sheets.indexOf(sheet), 0)),
    find: name =>
      sheets.find((entry, index) => nameOf(entry, index).toUpperCase() === name.toUpperCase()),
    strict,
  };
};

const frameXml =
  (placement: FramePlacement, extent: string): SheetChart['anchorXml'] =>
  (shapeId, relationshipId) => {
    const name = escapeXmlAttr(placement.name ?? `Chart ${shapeId}`);
    const description = placement.description
      ? ` descr="${escapeXmlAttr(placement.description)}"`
      : '';
    const frame = `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${shapeId + 1}" name="${name}"${description}/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext ${placement.to ? 'cx="0" cy="0"' : extent}/></xdr:xfrm><a:graphic><a:graphicData uri="${C_NS}"><c:chart xmlns:c="${C_NS}" r:id="${relationshipId}"/></a:graphicData></a:graphic></xdr:graphicFrame>`;
    return anchorElement(placement.from, placement.to, extent, frame, '');
  };

export const placeChartPart = (
  counters: PackageCounters,
  xml: string,
  related?: (chartPath: string) => Pick<DrawingTarget, 'parts' | 'overrides'>
): DrawingTarget => {
  const number = nextNumber(counters, 'chart');
  const path = `xl/charts/chart${number}.xml`;
  const extra = related?.(path);
  return {
    relationship: [CHART_RELATIONSHIP, `../charts/chart${number}.xml`],
    parts: [[path, xml], ...(extra?.parts ?? [])],
    overrides: [[path, CHART_CONTENT_TYPE], ...(extra?.overrides ?? [])],
  };
};

export const chartFrame = (
  placement: FramePlacement,
  chartType: SheetChart['chartType'],
  place: SheetChart['place']
): SheetChart => {
  const width = checkNumber('Chart width', placement.width ?? DEFAULT_SIZE.width, 1, MAX_PIXELS);
  const height = checkNumber(
    'Chart height',
    placement.height ?? DEFAULT_SIZE.height,
    1,
    MAX_PIXELS
  );
  return {
    chartType,
    drawingPackage,
    anchorXml: frameXml(placement, extentOf(width, height)),
    place,
  };
};

const buildChart = (
  placement: FramePlacement,
  options: ChartOptions,
  strict: boolean
): SheetChart => {
  const prepared = prepareChart(options);
  checkText(placement.name, 'Chart name');
  checkText(placement.description, 'Chart description');
  return chartFrame(placement, prepared.type, (counters, sheet) =>
    placeChartPart(counters, chartXml(prepared, sheetLookup(counters, sheet, strict)))
  );
};

export const chart = (range: string, options: ChartOptions): SheetChart => {
  const { start, end } = parseRange(range);
  const singleCell = start.row === end.row && start.col === end.col;
  return buildChart(
    {
      from: start,
      ...(singleCell ? {} : { to: { col: end.col + 1, row: end.row + 1 } }),
      width: options?.width,
      height: options?.height,
      name: options?.name,
      description: options?.description,
    },
    options,
    true
  );
};

const restoreModelled = ({
  range: _range,
  from,
  to,
  width,
  height,
  name,
  description,
  ...options
}: Exclude<ParsedChart, { type: 'unknown' }>): SheetChart =>
  buildChart({ from, to, width, height, name, description }, options, false);

export const restoreChart = (parsed: ParsedChart): SheetChart | undefined =>
  parsed.type === 'unknown' ? undefined : restoreModelled(parsed);
