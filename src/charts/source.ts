import { relationshipsPathFor, resolvePartPath } from '../core/package-paths';
import { nextNumber } from '../core/drawings';
import type { PackageCounters, SheetChart } from '../core/drawings';
import { escapeXml, escapeXmlAttr } from '../core/xml-escape';
import { decodeText } from '../reader/xml';
import type { ChartSource, SourcedChart } from '../reader/charts';
import { chartFrame, placeChartPart } from './index';

const SHARED_COUNTERS: Record<string, string> = {
  'xl/media/image': 'media',
  'xl/drawings/drawing': 'drawing',
  'xl/drawings/vmlDrawing': 'comments',
  'xl/comments': 'comments',
  'xl/charts/chart': 'chart',
  'xl/tables/table': 'table',
};
const RELATIONSHIP = /<(?:[\w.-]+:)?Relationship\b[^>]*>/g;
const TARGET = /(\sTarget\s*=\s*)(["'])([^"']*)\2/;
const EXTERNAL = /\sTargetMode\s*=\s*["']External["']/;
const CHART_FORMULA = /<((?:[\w.-]+:)?)f((?:\s[^<>]*)?)>([^<]*)<\/\1f\s*>/g;

const directoryOf = (path: string): string => path.slice(0, path.lastIndexOf('/'));

const withoutTrailingDigits = (text: string): string => {
  let end = text.length;
  while (end > 0 && text[end - 1] >= '0' && text[end - 1] <= '9') end--;
  return text.slice(0, end);
};

const renamedPath = (path: string, counters: PackageCounters): string => {
  const file = path.slice(path.lastIndexOf('/') + 1);
  const dot = file.lastIndexOf('.');
  const extension = dot > 0 ? file.slice(dot) : '';
  const stem = withoutTrailingDigits(dot > 0 ? file.slice(0, dot) : file) || 'part';
  const key = `${directoryOf(path)}/${stem}`;
  return `${key}${nextNumber(counters, SHARED_COUNTERS[key] ?? key)}${extension}`;
};

const rewriteTargets = (xml: string, owner: string, renamed: Map<string, string>): string =>
  xml.replace(RELATIONSHIP, tag => {
    const match = TARGET.exec(tag);
    if (!match || EXTERNAL.test(tag)) return tag;
    const target = renamed.get(resolvePartPath(directoryOf(owner), decodeText(match[3])));
    return target
      ? tag.replace(TARGET, (_, lead: string) => `${lead}"/${escapeXmlAttr(target)}"`)
      : '';
  });

export const rewriteChartFormulas = (xml: string, transform: (formula: string) => string): string =>
  xml.replace(CHART_FORMULA, (element, prefix: string, attributes: string, text: string) => {
    const formula = decodeText(text);
    const next = transform(formula);
    return next === formula ? element : `<${prefix}f${attributes}>${escapeXml(next)}</${prefix}f>`;
  });

export const sourceChart = (chart: SourcedChart, source: ChartSource): SheetChart =>
  chartFrame(chart, 'unknown', counters =>
    placeChartPart(counters, source.xml, chartPath => {
      const renamed = new Map([
        [source.path, chartPath],
        ...source.parts.map(part => [part.path, renamedPath(part.path, counters)] as const),
      ]);
      const relsOf = (rels: string | undefined, owner: string, path: string) =>
        rels === undefined
          ? []
          : [[relationshipsPathFor(path), rewriteTargets(rels, owner, renamed)] as const];
      return {
        parts: [
          ...relsOf(source.rels, source.path, chartPath),
          ...source.parts.flatMap(part => {
            const path = renamed.get(part.path) as string;
            return [[path, part.data] as const, ...relsOf(part.rels, part.path, path)];
          }),
        ],
        overrides: source.parts.map(
          part => [renamed.get(part.path) as string, part.contentType] as const
        ),
      };
    })
  );
