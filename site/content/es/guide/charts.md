---
title: Añade gráficos
description: Dibuja gráficos de columnas, barras, líneas, áreas, circulares, de anillo y de dispersión con chart(), lee los gráficos de un archivo con readCharts() y consérvalos en un viaje de ida y vuelta con Workbook.
group: Guía
groupOrder: 2
order: 4.6
---

# Añade gráficos

`chart(range, options)` prepara un gráfico para la lista `charts` de una hoja. El gráfico toma sus series de celdas del libro, y Excel lo dibuja a partir de esas celdas. `chart()` lleva consigo el código de los gráficos, así que un paquete que no la importa queda más pequeño.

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

`data: 'Sales!A1:C4'` toma la primera fila como nombres de las series y la primera columna como categorías, así que dibuja dos series, North y South, a lo largo de tres meses. Pasa `seriesBy: 'rows'` para leer una serie por fila.

## Series

Para elegir cada serie, pasa `series` en lugar de `data`:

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

| Campo | Valor |
| --- | --- |
| `values` | Los números, en una fila o una columna, como `'Sales!$B$2:$B$4'`. |
| `categories` | Las etiquetas bajo cada valor, en una fila o una columna. En un gráfico de dispersión, los valores de x. |
| `name` | El nombre de la serie: un texto, o `{ formula: 'Sales!$B$1' }` para leerlo de una celda. |
| `color` | Un color como `'#4472C4'`. |
| `type`, `secondaryAxis` | Dibuja esta serie con otro tipo o frente a un segundo eje de valores. Consulta [Combina columnas y una línea](#combina-columnas-y-una-linea). |

Un rango sin nombre de hoja, como `'B2:B4'`, apunta a la hoja del propio gráfico. Los rangos se escriben como referencias absolutas, y el nombre de la hoja va entre comillas cuando las necesita. Un rango que nombra una hoja que el libro no tiene lanza `INVALID_INPUT`.

## Tipos de gráfico

| `type` | Opciones |
| --- | --- |
| `'column'`, `'bar'` | `stacked: true` o `'percent'`, `gapWidth` de 0 a 500 (150 por defecto). `'bar'` dibuja barras horizontales. |
| `'line'` | `markers` (desactivado por defecto), `smooth`, `stacked`. |
| `'area'` | `stacked: true` o `'percent'`. |
| `'pie'` | Una serie. `colors` da un color a cada sector. |
| `'doughnut'` | Un anillo por serie, `holeSize` de 10 a 90 (50 por defecto), `colors` por sector. |
| `'scatter'` | `markers` (activado por defecto), `lines` (desactivado por defecto) y `smooth`. `categories` contiene los valores de x. |

En un gráfico de columnas, barras, líneas o áreas, `colors` da el color de cada serie que no tiene `color`. En un gráfico circular o de anillo, `color` pinta de un solo color todos los sectores de una serie y `colors` pinta cada sector.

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

### Combina columnas y una línea

En un gráfico de columnas, líneas o áreas, una serie puede poner `type` en `'column'`, `'line'` o `'area'`, y `secondaryAxis: true` la dibuja frente a un segundo eje de valores a la derecha. `secondaryYAxis` configura ese eje. Al menos una serie se queda en el eje principal.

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

## Títulos, leyenda, ejes y etiquetas

| Opción | Valor |
| --- | --- |
| `title` | El título del gráfico. Sin él, el gráfico no tiene título. Un `\n` empieza una línea nueva. |
| `legend` | `'bottom'` (por defecto), `'top'`, `'left'`, `'right'`, `'topRight'`, o `false` para no mostrar leyenda. |
| `xAxis` | El eje de categorías, o el eje x de un gráfico de dispersión. En un gráfico de barras es el vertical. |
| `yAxis` | El eje de valores. |
| `secondaryYAxis` | El segundo eje de valores, cuando una serie tiene `secondaryAxis: true`. |
| `dataLabels` | `{ value?, percent?, category?, seriesName? }`. `percent` necesita un gráfico circular o de anillo. |

Un eje es `{ title?, numberFormat?, gridlines?, min?, max? }`. `numberFormat` es un código de formato como `'0.0%'`; sin él, las etiquetas siguen el formato de las celdas. El eje de valores tiene líneas de cuadrícula por defecto y el de categorías no. `min` y `max` solo funcionan en ejes de valores. Un gráfico circular o de anillo no tiene ejes, así que pasar uno lanza un error.

## Dónde va un gráfico

- **Un rango, como `'E2:L18'`:** el gráfico cubre el rango y se mueve y cambia de tamaño con sus celdas.
- **Una celda, como `'E2'`:** el gráfico empieza en esa celda con `width` por `height` píxeles, 480 por 288 cuando no los pasas.

`name` y `description` definen el nombre del gráfico y el texto alternativo que anuncian los lectores de pantalla. Una hoja con imágenes y gráficos recibe un solo dibujo que contiene ambos.

## Valores en caché

La parte de un gráfico guarda una copia de los valores que muestra, para que un visor que no lee las celdas pueda dibujarlo igualmente. `chart()` llena esa copia con el `data` de la hoja a la que apunta cada rango: números, fechas, resultados de fórmulas y texto. Una celda vacía y una fórmula sin `result` dejan un hueco.

## Lee gráficos

El lector devuelve los gráficos de cada hoja cuando pasas `charts: readCharts()`. `readCharts()` lleva consigo el código que lee los gráficos, así que un paquete que solo lee celdas no lo incluye.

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

`sheet.charts` no existe en una hoja sin gráficos. Cada gráfico es un `ParsedChart`: las opciones que recibe `chart()`, como `type`, `series`, `title`, `legend`, `stacked` y los ejes, más el lugar donde está:

| Campo | Valor |
| --- | --- |
| `range`, `from`, `to` | Las celdas que cubre el gráfico, como en las [imágenes](../images/#lee-imagenes). |
| `width`, `height` | El tamaño en píxeles de un gráfico anclado a una celda. |
| `name`, `description` | El nombre del gráfico y su texto alternativo, cuando el archivo los tiene. |

El nombre de una serie que viene de una celda se lee como `{ formula, result? }`, donde `result` es el texto que guardó el archivo. Una opción con su valor por defecto no aparece, así que `chart(entry.range, entry)` vuelve a dibujar el mismo gráfico, salvo que una serie use un rango que `chart()` rechaza, como uno de varias áreas. Un gráfico que `chart()` no puede escribir, como uno 3D, radial, de cotizaciones, de burbujas o de superficie, un circular mezclado con una línea, o una serie con los valores escritos en el gráfico en lugar de un rango, se lee como `{ type: 'unknown' }` con su lugar. La lectura nunca lanza un error por un gráfico que no entiende. Las partes de dibujo y de gráfico cuentan para `maxPartBytes` y `maxTotalBytes`.

## Conserva gráficos en un Workbook

Pasa `charts: workbookCharts()` a [`Workbook.fromBuffer`](../workbook/#partes-opcionales) o a `fromFile`, y leen los gráficos de cada hoja, y `toBuffer` y `toBlob` los vuelven a escribir. Sin esa parte, un libro cargado descarta sus gráficos, así que un bundle que nunca conserva gráficos sigue siendo pequeño.

```ts title="workbook-charts.ts"
import fs from 'node:fs';
import { Workbook, workbookCharts } from 'excel-bridge';

const wb = Workbook.fromBuffer(fs.readFileSync('sales.xlsx'), { charts: workbookCharts() });
wb.insertRows('Sales', 1);
fs.writeFileSync('sales-copy.xlsx', wb.toBuffer());
```

Con la parte:

- Un gráfico que `readCharts()` modela se escribe de nuevo con `chart()`, en el mismo lugar, con las opciones de arriba y valores en caché nuevos. El formato que esas opciones no cubren, como las fuentes, los colores por punto, las líneas de tendencia y el estilo del gráfico, no se conserva.
- Cualquier otro gráfico, incluido uno cuyas series rechaza `chart()`, se copia tal como estaba, con las partes a las que enlaza, como sus partes de estilo y de colores, y se vuelve a colocar en sus celdas. Sus valores en caché se quedan como estaban.

Insertar o eliminar filas y columnas mueve y cambia de tamaño los gráficos como las [imágenes](../images/#conserva-imagenes-en-un-workbook), y los rangos de las series que apuntan a la hoja editada siguen a las celdas, en todas las hojas y también en los gráficos copiados tal cual. Un gráfico cuyas celdas se eliminan todas desaparece. Cambiar el nombre de una hoja o eliminarla no cambia los rangos de los gráficos que la nombran. `Workbook` no tiene métodos para añadir ni quitar gráficos.

## Lo que no hace

- `chart()` escribe los siete tipos de arriba. No escribe gráficos 3D, radiales, de cotizaciones, de burbujas, de superficie ni circulares con subgráfico, ni líneas de tendencia, barras de error, estilos de gráfico, fuentes o colores por punto aparte de los sectores de un gráfico circular o de anillo.
- Una serie lee un rango de una fila o una columna. No se aceptan rangos con nombre, rangos de varias áreas ni valores escritos en el gráfico.
- El [escritor de streaming](../streaming/) no acepta `charts`.
- [`streamSheetRows`](../reading/#lee-un-archivo-grande-fila-por-fila) no lee gráficos. `readCharts()` omite un gráfico dentro de un grupo, un gráfico anclado a una posición fija de la hoja y el gráfico de una hoja de gráfico, que solo contiene un gráfico.
