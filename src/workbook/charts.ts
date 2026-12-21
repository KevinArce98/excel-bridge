import { restoreChart } from '../charts';
import { rewriteChartFormulas, sourceChart } from '../charts/source';
import type { SheetChart } from '../core/drawings';
import { readChartSources } from '../reader/charts';
import type { SourcedChart } from '../reader/charts';
import type { WorkbookChartsPart } from './parts';

const modelledChart = (entry: SourcedChart): SheetChart | undefined => {
  try {
    return restoreChart(entry);
  } catch {
    return undefined;
  }
};

const restoreWorkbookChart = (entry: SourcedChart): SheetChart[] => {
  const modelled = modelledChart(entry);
  if (modelled) return [modelled];
  return entry.source ? [sourceChart(entry, entry.source)] : [];
};

const shiftChart = (chart: SourcedChart, move: (formula: string) => string): SourcedChart => {
  const next = { ...chart } as SourcedChart;
  if (next.type !== 'unknown') {
    next.series = next.series.map(series => ({
      ...series,
      values: move(series.values),
      ...(series.categories === undefined ? {} : { categories: move(series.categories) }),
      ...(typeof series.name === 'object'
        ? { name: { ...series.name, formula: move(series.name.formula) } }
        : {}),
    }));
  }
  if (chart.source) {
    next.source = { ...chart.source, xml: rewriteChartFormulas(chart.source.xml, move) };
  }
  return next;
};

export const workbookCharts = (): WorkbookChartsPart => ({
  kind: 'workbookCharts',
  reader: readChartSources(),
  restore: restoreWorkbookChart,
  shift: shiftChart,
});
