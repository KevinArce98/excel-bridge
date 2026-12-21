import { relationshipIdOf, relationshipsPathFor } from '../core/package-paths';
import { extractBinaryParts, extractParts } from '../core/zip-manager';
import type {
  ChartAxis,
  ChartDataLabels,
  ChartDefinition,
  ChartLegendPosition,
  ChartSeries,
  ChartType,
} from '../core/types';
import { extractText, toArray } from './cells';
import {
  child,
  contentTypeOf,
  directoryOf,
  parseOptional,
  pixels,
  pointOf,
  rangeOf,
  relationshipTargets,
} from './images';
import type { ImageAnchorPoint, ImageArchive } from './images';
import type { XmlTree } from './xml';

export interface ChartPlacement {
  range: string;
  from: ImageAnchorPoint;
  to?: ImageAnchorPoint;
  width?: number;
  height?: number;
  name?: string;
  description?: string;
}

export type ParsedChart = (ChartDefinition | { type: 'unknown' }) & ChartPlacement;

export interface ReadChartsPart {
  readonly kind: 'readCharts';
  readonly read: (archive: ImageArchive) => Array<ParsedChart[] | undefined>;
}

export interface ChartSourcePart {
  path: string;
  data: Uint8Array;
  contentType: string;
  rels?: string;
}

export interface ChartSource {
  path: string;
  xml: string;
  rels?: string;
  parts: ChartSourcePart[];
}

export type SourcedChart = ParsedChart & { source?: ChartSource };

type GroupType = ChartType;

interface ChartGroup {
  type: GroupType;
  element: XmlTree;
  secondary: boolean;
  axes: string[];
}

interface OrderedSeries {
  order: number;
  series: ChartSeries;
  group: ChartGroup;
  element: XmlTree;
}

const DRAWING_RELATIONSHIP = /\/drawing$/;
const CHART_RELATIONSHIP = /\/chart$/;
const MAX_SOURCE_DEPTH = 4;

const GROUP_TYPES: Record<string, GroupType> = {
  barChart: 'column',
  lineChart: 'line',
  areaChart: 'area',
  pieChart: 'pie',
  doughnutChart: 'doughnut',
  scatterChart: 'scatter',
};
const OTHER_GROUPS = new Set([
  'bar3DChart',
  'line3DChart',
  'area3DChart',
  'pie3DChart',
  'ofPieChart',
  'radarChart',
  'stockChart',
  'surfaceChart',
  'surface3DChart',
  'bubbleChart',
]);
const COMBO_TYPES: readonly GroupType[] = ['column', 'line', 'area'];
const LEGEND_POSITIONS: Record<string, ChartLegendPosition> = {
  t: 'top',
  b: 'bottom',
  l: 'left',
  r: 'right',
  tr: 'topRight',
};

const localName = (key: string): string => key.slice(key.indexOf(':') + 1);

const valueOf = (element: unknown): string | undefined => {
  const value = child(element, 'val');
  return typeof value === 'string' ? value : undefined;
};

const flagOf = (element: unknown): boolean | undefined => {
  if (element === undefined) return undefined;
  const value = valueOf(element);
  return value !== '0' && value !== 'false';
};

const numberOf = (element: unknown): number | undefined => {
  const value = valueOf(element);
  const number = value === undefined || value.trim() === '' ? NaN : Number(value);
  return Number.isFinite(number) ? number : undefined;
};

const formulaOf = (source: unknown): string | undefined => {
  for (const kind of ['numRef', 'strRef', 'multiLvlStrRef']) {
    const reference = child(source, kind);
    if (reference !== undefined) {
      const formula = extractText(child(reference, 'f')).trim();
      return formula || undefined;
    }
  }
  return undefined;
};

const cachedText = (reference: unknown): string | undefined => {
  const point = toArray(child(child(reference, 'strCache'), 'pt'))[0];
  return point === undefined ? undefined : extractText(child(point, 'v'));
};

const richTextOf = (title: unknown): string | undefined => {
  const text = child(title, 'tx');
  const rich = child(text, 'rich');
  if (rich !== undefined) {
    return toArray(child(rich, 'p'))
      .map(paragraph =>
        toArray(child(paragraph, 'r'))
          .map(run => extractText(child(run, 't')))
          .join('')
      )
      .join('\n');
  }
  return cachedText(child(text, 'strRef'));
};

const colorOf = (shape: unknown): string | undefined => {
  const value = valueOf(child(child(shape, 'solidFill'), 'srgbClr'));
  return value && /^[0-9A-Fa-f]{6}$/.test(value) ? `#${value.toUpperCase()}` : undefined;
};

const seriesColor = (element: unknown, type: GroupType): string | undefined => {
  const shape = child(element, 'spPr');
  return type === 'line' || type === 'scatter' ? colorOf(child(shape, 'ln')) : colorOf(shape);
};

const hidesLine = (element: unknown): boolean =>
  child(child(child(element, 'spPr'), 'ln'), 'noFill') !== undefined;

const hidesMarker = (element: unknown): boolean =>
  valueOf(child(child(element, 'marker'), 'symbol')) === 'none';

const nameOf = (element: unknown): ChartSeries['name'] | 'literal' => {
  const text = child(element, 'tx');
  if (text === undefined || text === '') return undefined;
  const reference = child(text, 'strRef');
  if (reference !== undefined) {
    const formula = extractText(child(reference, 'f')).trim();
    if (!formula) return 'literal';
    const result = cachedText(reference);
    return result === undefined ? { formula } : { formula, result };
  }
  const value = child(text, 'v');
  return value === undefined ? 'literal' : extractText(value);
};

const groupsOf = (plotArea: XmlTree): ChartGroup[] | undefined => {
  const crossesMax = new Set<string>();
  for (const axis of toArray(child(plotArea, 'valAx'))) {
    const id = valueOf(child(axis, 'axId'));
    if (id !== undefined && valueOf(child(axis, 'crosses')) === 'max') crossesMax.add(id);
  }
  const groups: ChartGroup[] = [];
  for (const key of Object.keys(plotArea)) {
    const name = localName(key);
    if (OTHER_GROUPS.has(name)) return undefined;
    const kind = Object.hasOwn(GROUP_TYPES, name) ? GROUP_TYPES[name] : undefined;
    if (!kind) continue;
    for (const element of toArray(plotArea[key])) {
      const axes = toArray(child(element, 'axId')).flatMap(axis => valueOf(axis) ?? []);
      const type = kind === 'column' && valueOf(child(element, 'barDir')) === 'bar' ? 'bar' : kind;
      groups.push({
        type,
        element,
        axes,
        secondary: type !== 'scatter' && axes.some(id => crossesMax.has(id)),
      });
    }
  }
  if (groups.length === 0) return undefined;
  const combinable =
    groups.length === 1 ||
    groups.every(group => COMBO_TYPES.includes(group.type)) ||
    groups.every(group => group.type === 'bar');
  return combinable ? groups : undefined;
};

const seriesOf = (groups: ChartGroup[]): OrderedSeries[] | undefined => {
  const ordered: OrderedSeries[] = [];
  for (const group of groups) {
    const scatter = group.type === 'scatter';
    for (const element of toArray(child(group.element, 'ser'))) {
      const valuesSource = child(element, scatter ? 'yVal' : 'val');
      const categoriesSource = child(element, scatter ? 'xVal' : 'cat');
      const values = formulaOf(valuesSource);
      const categories = formulaOf(categoriesSource);
      const name = nameOf(element);
      if (!values || (categoriesSource !== undefined && !categories) || name === 'literal') {
        return undefined;
      }
      const color = seriesColor(element, group.type);
      ordered.push({
        order: numberOf(child(element, 'order')) ?? ordered.length,
        group,
        element,
        series: {
          ...(name === undefined ? {} : { name }),
          values,
          ...(categories ? { categories } : {}),
          ...(color ? { color } : {}),
          ...(group.secondary ? { secondaryAxis: true } : {}),
        },
      });
    }
  }
  return ordered.sort((first, second) => first.order - second.order);
};

const axisElements = (plotArea: XmlTree): Map<string, { element: XmlTree; value: boolean }> => {
  const axes = new Map<string, { element: XmlTree; value: boolean }>();
  for (const key of Object.keys(plotArea)) {
    const name = localName(key);
    if (name !== 'catAx' && name !== 'valAx' && name !== 'dateAx') continue;
    for (const element of toArray(plotArea[key])) {
      const id = valueOf(child(element, 'axId'));
      if (id !== undefined) axes.set(id, { element, value: name === 'valAx' });
    }
  }
  return axes;
};

const axisOf = (
  element: XmlTree | undefined,
  hasScale: boolean,
  defaultGridlines: boolean
): ChartAxis | undefined => {
  if (!element) return undefined;
  const axis: ChartAxis = {};
  const title = child(element, 'title');
  if (title !== undefined) axis.title = richTextOf(title) ?? 'Axis Title';
  const format = child(element, 'numFmt');
  const code = child(format, 'formatCode');
  const linked = child(format, 'sourceLinked');
  if (typeof code === 'string' && code !== 'General' && linked !== '1' && linked !== 'true') {
    axis.numberFormat = code;
  }
  const gridlines = child(element, 'majorGridlines') !== undefined;
  if (gridlines !== defaultGridlines) axis.gridlines = gridlines;
  if (hasScale) {
    const scaling = child(element, 'scaling');
    const min = numberOf(child(scaling, 'min'));
    const max = numberOf(child(scaling, 'max'));
    if (min !== undefined) axis.min = min;
    if (max !== undefined) axis.max = max;
  }
  return Object.keys(axis).length > 0 ? axis : undefined;
};

const dataLabelsOf = (group: ChartGroup, first: XmlTree): ChartDataLabels | undefined => {
  const labels = child(group.element, 'dLbls') ?? child(first, 'dLbls');
  if (labels === undefined || flagOf(child(labels, 'delete'))) return undefined;
  const result: ChartDataLabels = {};
  const flags = [
    ['value', 'showVal'],
    ['percent', 'showPercent'],
    ['category', 'showCatName'],
    ['seriesName', 'showSerName'],
  ] as const;
  for (const [option, element] of flags) {
    if (flagOf(child(labels, element))) result[option] = true;
  }
  return Object.keys(result).length > 0 ? result : undefined;
};

const pointColorsOf = (element: XmlTree): string[] | undefined => {
  const colors: string[] = [];
  for (const point of toArray(child(element, 'dPt'))) {
    const index = numberOf(child(point, 'idx'));
    const color = colorOf(child(point, 'spPr'));
    if (index === undefined || !color) return undefined;
    colors[index] = color;
  }
  if (colors.length === 0 || colors.some(color => color === undefined)) return undefined;
  for (let index = 0; index < colors.length; index++) if (!(index in colors)) return undefined;
  return colors;
};

const legendOf = (chart: XmlTree): ChartLegendPosition | false => {
  const legend = child(chart, 'legend');
  if (legend === undefined) return false;
  const position = valueOf(child(legend, 'legendPos')) ?? 'r';
  return Object.hasOwn(LEGEND_POSITIONS, position) ? LEGEND_POSITIONS[position] : 'right';
};

export const parseChartModel = (xml: string | undefined): ChartDefinition | undefined => {
  const chart = child(child(parseOptional(xml), 'chartSpace'), 'chart');
  const plotArea = child(chart, 'plotArea');
  if (!plotArea || typeof plotArea !== 'object') return undefined;
  const groups = groupsOf(plotArea);
  const ordered = groups && seriesOf(groups);
  if (!groups || !ordered) return undefined;
  const main = (ordered[0]?.group ?? groups[0]).type;
  const mainGroup = groups.find(group => group.type === main) as ChartGroup;
  const series = ordered.map(({ series: entry, group }) =>
    group.type === main ? entry : { ...entry, type: group.type as ChartSeries['type'] }
  );
  const lineGroups = groups.filter(group => group.type === 'line' || group.type === 'scatter');
  const lineSeries = ordered.filter(entry => lineGroups.includes(entry.group));
  const definition: ChartDefinition = { type: main, series };

  const titleElement = child(chart, 'title');
  if (titleElement !== undefined) {
    const firstName = series.length === 1 ? series[0].name : undefined;
    definition.title =
      richTextOf(titleElement) ??
      (typeof firstName === 'string' ? firstName : firstName?.result) ??
      'Chart Title';
  }
  const legend = legendOf(chart);
  if (legend !== 'bottom') definition.legend = legend;

  const grouping = valueOf(child(mainGroup.element, 'grouping'));
  if (grouping === 'stacked') definition.stacked = true;
  if (grouping === 'percentStacked') definition.stacked = 'percent';

  const axes = axisElements(plotArea);
  const primary = groups.find(group => !group.secondary) ?? mainGroup;
  const secondary = groups.find(group => group.secondary);
  const [first, second] = primary.axes.map(id => axes.get(id));
  if (main === 'scatter') {
    const horizontal = /^[bt]$/.test(valueOf(child(first?.element, 'axPos')) ?? 'b');
    const [xAxis, yAxis] = horizontal ? [first, second] : [second, first];
    const x = axisOf(xAxis?.element, true, false);
    const y = axisOf(yAxis?.element, true, true);
    if (x) definition.xAxis = x;
    if (y) definition.yAxis = y;
  } else if (main !== 'pie' && main !== 'doughnut') {
    const [categoryAxis, valueAxis] = first?.value ? [second, first] : [first, second];
    const x = axisOf(categoryAxis?.element, false, false);
    const y = axisOf(valueAxis?.element, true, true);
    if (x) definition.xAxis = x;
    if (y) definition.yAxis = y;
    const secondaryValue = secondary?.axes.map(id => axes.get(id)).find(axis => axis?.value);
    const secondaryYAxis = axisOf(secondaryValue?.element, true, false);
    if (secondaryYAxis) definition.secondaryYAxis = secondaryYAxis;
  }

  const firstSeries = ordered[0]?.element;
  const dataLabels = firstSeries && dataLabelsOf(ordered[0].group, firstSeries);
  if (dataLabels) definition.dataLabels = dataLabels;
  if ((main === 'pie' || main === 'doughnut') && firstSeries) {
    const colors = pointColorsOf(firstSeries);
    if (colors) definition.colors = colors;
  }
  const gapWidth = numberOf(child(mainGroup.element, 'gapWidth'));
  if ((main === 'column' || main === 'bar') && gapWidth !== undefined && gapWidth !== 150) {
    definition.gapWidth = gapWidth;
  }
  const holeSize = numberOf(child(mainGroup.element, 'holeSize'));
  if (main === 'doughnut' && holeSize !== undefined && holeSize !== 50) {
    definition.holeSize = holeSize;
  }
  if (lineSeries.length > 0) {
    const markersShown =
      lineGroups.some(
        group => group.type === 'scatter' || flagOf(child(group.element, 'marker')) !== false
      ) && lineSeries.some(entry => !hidesMarker(entry.element));
    if (markersShown !== (main === 'scatter')) definition.markers = markersShown;
    if (lineSeries.some(entry => flagOf(child(entry.element, 'smooth')))) definition.smooth = true;
  }
  if (main === 'scatter') {
    const style = valueOf(child(mainGroup.element, 'scatterStyle'));
    if (
      style !== 'marker' &&
      style !== 'none' &&
      lineSeries.some(entry => !hidesLine(entry.element))
    ) {
      definition.lines = true;
    }
  }
  return definition;
};

const placementsOf = (
  root: unknown,
  charts: Map<string, string>
): Array<ChartPlacement & { path: string; order: number }> =>
  (['twoCellAnchor', 'oneCellAnchor'] as const).flatMap(kind =>
    toArray(child(root, kind)).flatMap(anchor => {
      const twoCell = kind === 'twoCellAnchor';
      const from = pointOf(child(anchor, 'from'));
      const to = twoCell ? pointOf(child(anchor, 'to')) : undefined;
      if (!from || (twoCell && !to)) return [];
      return toArray(child(anchor, 'graphicFrame')).flatMap(frame => {
        const reference = child(child(child(frame, 'graphic'), 'graphicData'), 'chart');
        const id = relationshipIdOf(reference);
        const path = id === undefined ? undefined : charts.get(id);
        if (!path) return [];
        const properties = child(child(frame, 'nvGraphicFramePr'), 'cNvPr');
        const extent = twoCell ? undefined : child(anchor, 'ext');
        const width = pixels(child(extent, 'cx'));
        const height = pixels(child(extent, 'cy'));
        const name = child(properties, 'name');
        const description = child(properties, 'descr');
        return [
          {
            path,
            order: Number(child(properties, 'id')) || 0,
            range: rangeOf(from, to),
            from,
            ...(to ? { to } : {}),
            ...(width > 0 && height > 0 ? { width, height } : {}),
            ...(typeof name === 'string' && name ? { name } : {}),
            ...(typeof description === 'string' && description ? { description } : {}),
          },
        ];
      });
    })
  );

const relationshipsOf = (rels: string | undefined, owner: string): string[] => [
  ...relationshipTargets(rels, directoryOf(owner), /./).values(),
];

const collectSources = (
  { bytes, files, budget }: ImageArchive,
  chartPaths: Set<string>,
  chartFiles: Record<string, string>
): Map<string, ChartSource> => {
  const rels = new Map<string, string>();
  const data = new Map<string, Uint8Array>();
  const seen = new Set(chartPaths);
  let frontier = [...chartPaths];
  for (let depth = 0; frontier.length > 0 && depth < MAX_SOURCE_DEPTH; depth++) {
    const relsPaths = new Map(frontier.map(path => [relationshipsPathFor(path), path]));
    const found = extractParts(bytes, path => relsPaths.has(path), budget);
    const next: string[] = [];
    for (const [relsPath, owner] of relsPaths) {
      const xml = found[relsPath];
      if (xml === undefined) continue;
      rels.set(owner, xml);
      for (const target of relationshipsOf(xml, owner)) {
        if (seen.has(target)) continue;
        seen.add(target);
        next.push(target);
      }
    }
    const wanted = new Set(next);
    const parts = extractBinaryParts(bytes, path => wanted.has(path), budget);
    for (const [path, content] of Object.entries(parts)) data.set(path, content);
    frontier = next.filter(path => data.has(path));
  }
  const types = parseOptional(files['[Content_Types].xml'])?.Types;
  const sources = new Map<string, ChartSource>();
  for (const path of chartPaths) {
    const closure: string[] = [];
    const queue = [path];
    while (queue.length > 0) {
      const owner = queue.shift() as string;
      for (const target of relationshipsOf(rels.get(owner), owner)) {
        if (target === path || closure.includes(target) || !data.has(target)) continue;
        closure.push(target);
        queue.push(target);
      }
    }
    sources.set(path, {
      path,
      xml: chartFiles[path],
      ...(rels.has(path) ? { rels: rels.get(path) } : {}),
      parts: closure.map(part => ({
        path: part,
        data: data.get(part) as Uint8Array,
        contentType: contentTypeOf(
          types,
          part,
          part.slice(part.lastIndexOf('.') + 1).toLowerCase()
        ),
        ...(rels.has(part) ? { rels: rels.get(part) } : {}),
      })),
    });
  }
  return sources;
};

const readSheetCharts = (archive: ImageArchive, keepSource: boolean) => {
  const { bytes, files, sheetPaths, budget } = archive;
  const drawingPaths = sheetPaths.map(path =>
    path
      ? [
          ...relationshipTargets(
            files[relationshipsPathFor(path)],
            directoryOf(path),
            DRAWING_RELATIONSHIP
          ).values(),
        ][0]
      : undefined
  );
  const wanted = new Set(drawingPaths.filter((path): path is string => path !== undefined));
  if (wanted.size === 0) return sheetPaths.map(() => undefined);
  const wantedRels = new Set([...wanted].map(relationshipsPathFor));
  const drawingFiles = extractParts(
    bytes,
    path => wanted.has(path) || wantedRels.has(path),
    budget
  );
  const placed = new Map<string, ReturnType<typeof placementsOf>>();
  for (const drawing of wanted) {
    const charts = relationshipTargets(
      drawingFiles[relationshipsPathFor(drawing)],
      directoryOf(drawing),
      CHART_RELATIONSHIP
    );
    const root = child(parseOptional(drawingFiles[drawing]), 'wsDr');
    placed.set(
      drawing,
      placementsOf(root, charts).sort((first, second) => first.order - second.order)
    );
  }
  const chartPaths = new Set([...placed.values()].flat().map(entry => entry.path));
  const chartFiles = extractParts(bytes, path => chartPaths.has(path), budget);
  const sources = keepSource
    ? collectSources(archive, new Set(Object.keys(chartFiles)), chartFiles)
    : undefined;
  const models = new Map<string, ChartDefinition | undefined>();
  for (const [path, xml] of Object.entries(chartFiles)) {
    let model: ChartDefinition | undefined;
    try {
      model = parseChartModel(xml);
    } catch {
      model = undefined;
    }
    models.set(path, model);
  }
  return drawingPaths.map(drawing => {
    const charts = (drawing ? (placed.get(drawing) ?? []) : []).flatMap(
      ({ path, order: _order, ...placement }): SourcedChart[] => {
        if (!(path in chartFiles)) return [];
        const source = sources?.get(path);
        return [
          {
            ...(models.get(path) ?? { type: 'unknown' as const }),
            ...placement,
            ...(source ? { source } : {}),
          },
        ];
      }
    );
    return charts.length > 0 ? charts : undefined;
  });
};

export const readCharts = (): ReadChartsPart => ({
  kind: 'readCharts',
  read: archive => readSheetCharts(archive, false),
});

export const readChartSources = (): ReadChartsPart => ({
  kind: 'readCharts',
  read: archive => readSheetCharts(archive, true),
});
