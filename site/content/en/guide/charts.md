---
title: Add charts
description: Draw column, bar, line, area, pie, doughnut and scatter charts with chart(), read the charts of a file with readCharts(), and keep them through a Workbook round trip.
group: Guide
groupOrder: 2
order: 4.6
---

# Add charts

`chart(range, options)` prepares a chart for a sheet's `charts` list. The chart reads its series from cells of the workbook and is drawn by Excel from those cells. `chart()` carries the chart code with it, so a bundle that does not import it stays smaller.

```ts title="sales-chart.ts"
import fs from 'node:fs';
import { ExcelWriter, chart } from 'excel-bridge';

const bytes = new ExcelWriter().createWorkbookBuffer([
  {
    data: [
      ['Month', 'North', 'South'],
      ['Jan', 120, 80],
      ['Feb', 150, 95],
      ['Mar', 170, 110],
    ],
    options: { name: 'Sales' },
    charts: [
      chart('E2:L18', {
        type: 'column',
        data: 'Sales!A1:C4',
        title: 'Units by month',
        yAxis: { title: 'Units', numberFormat: '#,##0' },
      }),
    ],
  },
]);

fs.writeFileSync('sales-chart.xlsx', bytes);
```

`data: 'Sales!A1:C4'` takes the first row as the series names and the first column as the categories, so it draws two series, North and South, over three months. Pass `seriesBy: 'rows'` to read one series per row instead.

## Series

To choose each series, pass `series` instead of `data`:

```ts title="series.ts"
import { chart } from 'excel-bridge';

const monthly = chart('E2:L18', {
  type: 'column',
  series: [
    {
      name: { formula: 'Sales!$B$1' },
      values: 'Sales!$B$2:$B$4',
      categories: 'Sales!$A$2:$A$4',
      color: '#4472C4',
    },
    { name: 'South', values: 'Sales!C2:C4', categories: 'Sales!A2:A4' },
  ],
});
```

| Field | Value |
| --- | --- |
| `values` | The numbers, as one row or one column, such as `'Sales!$B$2:$B$4'`. |
| `categories` | The labels under each value, one row or one column. On a scatter chart, the x values. |
| `name` | The series name: text, or `{ formula: 'Sales!$B$1' }` to read it from a cell. |
| `color` | A colour such as `'#4472C4'`. |
| `type`, `secondaryAxis` | Draw this series as another type or against a second value axis. See [Combine columns and a line](#combine-columns-and-a-line). |

A range without a sheet name, such as `'B2:B4'`, points at the chart's own sheet. Ranges are written as absolute references, and the sheet name is quoted when it needs quotes. A range that names a sheet the workbook does not have throws `INVALID_INPUT`.

## Chart types

| `type` | Options |
| --- | --- |
| `'column'`, `'bar'` | `stacked: true` or `'percent'`, `gapWidth` from 0 to 500 (150 by default). `'bar'` draws horizontal bars. |
| `'line'` | `markers` (off by default), `smooth`, `stacked`. |
| `'area'` | `stacked: true` or `'percent'`. |
| `'pie'` | One series. `colors` gives one colour per slice. |
| `'doughnut'` | One ring per series, `holeSize` from 10 to 90 (50 by default), `colors` per slice. |
| `'scatter'` | `markers` (on by default), `lines` (off by default) and `smooth`. `categories` holds the x values. |

On a column, bar, line or area chart, `colors` gives the colour of each series that has no `color`. On a pie or doughnut chart, `color` paints every slice of a series one colour and `colors` paints each slice.

```ts title="line-and-pie.ts"
import { ExcelWriter, chart } from 'excel-bridge';

const months = [
  ['Month', 'Visits'],
  ['Jan', 1200],
  ['Feb', 1350],
  ['Mar', 1600],
];

new ExcelWriter().createWorkbookBuffer([
  {
    data: months,
    charts: [
      chart('D2:J14', {
        type: 'line',
        data: 'A1:B4',
        markers: true,
        smooth: true,
        legend: false,
      }),
      chart('D16:J28', {
        type: 'pie',
        data: 'A1:B4',
        colors: ['#4472C4', '#ED7D31', '#A5A5A5'],
        dataLabels: { percent: true, category: true },
      }),
    ],
  },
]);
```

```ts title="scatter.ts"
import { ExcelWriter, chart } from 'excel-bridge';

new ExcelWriter().createWorkbookBuffer([
  {
    data: [
      ['Height', 'Weight'],
      [160, 55],
      [172, 68],
      [181, 80],
    ],
    options: { name: 'Sample' },
    charts: [
      chart('D2:J16', {
        type: 'scatter',
        series: [{ name: 'People', values: 'Sample!B2:B4', categories: 'Sample!A2:A4' }],
        xAxis: { title: 'cm', min: 150, max: 190 },
        yAxis: { title: 'kg' },
      }),
    ],
  },
]);
```

### Combine columns and a line

On a column, line or area chart, a series can set `type` to `'column'`, `'line'` or `'area'`, and `secondaryAxis: true` draws it against a second value axis on the right. `secondaryYAxis` sets that axis. At least one series stays on the primary axis.

```ts title="combo.ts"
import { ExcelWriter, chart } from 'excel-bridge';

new ExcelWriter().createWorkbookBuffer([
  {
    data: [
      ['Month', 'Revenue', 'Margin'],
      ['Jan', 12000, 0.21],
      ['Feb', 15000, 0.24],
      ['Mar', 17000, 0.19],
    ],
    options: { name: 'Results' },
    charts: [
      chart('E2:L18', {
        type: 'column',
        title: 'Revenue and margin',
        series: [
          { name: 'Revenue', values: 'Results!B2:B4', categories: 'Results!A2:A4' },
          {
            name: 'Margin',
            values: 'Results!C2:C4',
            categories: 'Results!A2:A4',
            type: 'line',
            secondaryAxis: true,
          },
        ],
        yAxis: { numberFormat: '#,##0' },
        secondaryYAxis: { numberFormat: '0%' },
        markers: true,
      }),
    ],
  },
]);
```

## Titles, legend, axes and labels

| Option | Value |
| --- | --- |
| `title` | The chart title. Without it, the chart has no title. A `\n` starts a new line. |
| `legend` | `'bottom'` (the default), `'top'`, `'left'`, `'right'`, `'topRight'`, or `false` for no legend. |
| `xAxis` | The category axis, or the x axis of a scatter chart. On a bar chart it is the vertical one. |
| `yAxis` | The value axis. |
| `secondaryYAxis` | The second value axis, when a series has `secondaryAxis: true`. |
| `dataLabels` | `{ value?, percent?, category?, seriesName? }`. `percent` needs a pie or doughnut chart. |

An axis is `{ title?, numberFormat?, gridlines?, min?, max? }`. `numberFormat` is a format code such as `'0.0%'`; without it, the labels follow the format of the cells. The value axis has gridlines by default and the category axis does not. `min` and `max` work on value axes only. A pie or doughnut chart has no axes, so passing one throws.

## Where a chart goes

- **A range, such as `'E2:L18'`:** the chart covers the range and moves and resizes with its cells.
- **One cell, such as `'E2'`:** the chart starts at that cell at `width` by `height` pixels, 480 by 288 when you do not pass them.

`name` and `description` set the chart's name and the alternative text that screen readers announce. A sheet with images and charts gets one drawing that holds both.

## Cached values

A chart part stores a copy of the values it shows, so that a viewer that does not read the cells can still draw it. `chart()` fills that copy from the `data` of the sheet each range points at: numbers, dates, formula results and text. An empty cell and a formula without a `result` leave a gap.

## Read charts

The reader returns the charts of each sheet when you pass `charts: readCharts()`. `readCharts()` carries the code that reads charts, so a bundle that reads only cells does not include it.

```ts title="read-charts.ts"
import fs from 'node:fs';
import { ExcelReader, readCharts } from 'excel-bridge';

const reader = new ExcelReader({ charts: readCharts() });
const { sheets } = reader.parseFromBuffer(fs.readFileSync('data.xlsx'));

for (const entry of sheets[0].charts ?? []) {
  if (entry.type === 'unknown') {
    console.log('A chart excel-bridge does not model at', entry.range);
  } else {
    console.log(entry.type, entry.range, entry.title, entry.series.map(series => series.values));
  }
}
```

`sheet.charts` is missing for a sheet without charts. Each chart is a `ParsedChart`: the options `chart()` takes, such as `type`, `series`, `title`, `legend`, `stacked` and the axes, plus where it sits:

| Field | Value |
| --- | --- |
| `range`, `from`, `to` | The cells the chart covers, as for [images](../images/#read-images). |
| `width`, `height` | The size in pixels of a chart anchored to one cell. |
| `name`, `description` | The chart name and its alternative text, when the file has them. |

A series name that comes from a cell reads as `{ formula, result? }`, where `result` is the text the file cached. An option left at its default is missing, so `chart(entry.range, entry)` draws the same chart again, unless a series uses a range `chart()` rejects, such as one of several areas. A chart that `chart()` cannot write, such as a 3D, radar, stock, bubble or surface chart, a pie mixed with a line, or a series with values typed into the chart instead of a range, reads as `{ type: 'unknown' }` with its place. Reading never throws on a chart it does not understand. The drawing and chart parts count toward `maxPartBytes` and `maxTotalBytes`.

## Keep charts in a Workbook

Pass `charts: workbookCharts()` to [`Workbook.fromBuffer`](../workbook/#optional-parts) or `fromFile`, and they read the charts of every sheet, and `toBuffer` and `toBlob` write them back. Without it, a loaded workbook drops its charts, so a bundle that never keeps charts stays small.

```ts title="workbook-charts.ts"
import fs from 'node:fs';
import { Workbook, workbookCharts } from 'excel-bridge';

const wb = Workbook.fromBuffer(fs.readFileSync('sales.xlsx'), { charts: workbookCharts() });
wb.insertRows('Sales', 1);
fs.writeFileSync('sales-copy.xlsx', wb.toBuffer());
```

With the part:

- A chart `readCharts()` models is written again with `chart()`, at the same place, with the options above and fresh cached values. Formatting those options do not cover, such as fonts, per-point colours, trendlines and the chart style, is not kept.
- Any other chart, including one whose series `chart()` rejects, is copied as it was, with the parts it links to, such as its chart style and colour parts, and placed at its cells again. Its cached values are kept as they were.

Inserting or deleting rows and columns moves and resizes charts like [images](../images/#keep-images-in-a-workbook), and the series ranges that point at the edited sheet follow the cells, on every sheet and in charts copied as they were. A chart whose cells are all deleted is removed. Renaming or removing a sheet does not change chart ranges that name it. `Workbook` has no methods to add or remove charts.

## What it does not do

- `chart()` writes the seven types above. It does not write 3D, radar, stock, bubble, surface or pie-of-pie charts, trendlines, error bars, chart styles, fonts or per-point colours other than pie and doughnut slices.
- A series reads one range of one row or one column. Named ranges, ranges of several areas and values typed into the chart are not accepted.
- The [streaming writer](../streaming/) does not take `charts`.
- [`streamSheetRows`](../reading/#read-a-large-file-row-by-row) does not read charts. `readCharts()` skips a chart inside a group, a chart anchored to a fixed position on the sheet and the chart of a chart sheet, which holds only a chart.
