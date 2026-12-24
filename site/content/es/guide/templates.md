---
title: Rellena una plantilla
description: Rellena marcadores, repite una fila de plantilla, cambia celdas o inserta y elimina filas y columnas de un .xlsx existente y conserva sus imágenes, gráficos, tablas dinámicas, configuración de impresión y estilos.
group: Guía
groupOrder: 2
order: 7.5
---

# Rellena una plantilla

`fillTemplate` y `patchWorkbook` cambian valores de celdas en un `.xlsx` existente, pueden repetir una fila de plantilla con estilo una vez por elemento o insertar y eliminar filas y columnas, y copian sin cambios todas las demás partes del archivo. Una plantilla hecha en Excel conserva sus logotipos, gráficos, tablas dinámicas, comentarios, tablas de Excel, nombres definidos, configuración de impresión, temas, macros y estilos.

`Workbook` conserva la mayoría de esas partes cuando le pasas sus [partes opcionales](../workbook/#partes-opcionales), pero reconstruye las hojas, los estilos y la parte del libro a partir de lo que modela la biblioteca (consulta [Qué conserva un ciclo de ida y vuelta](../workbook/#que-conserva-un-ciclo-de-ida-y-vuelta)). Usa estas dos funciones cuando el archivo viene de un diseñador y debe quedar tal cual.

```ts title="invoice.ts" run=false
import fs from 'node:fs';
import { fillTemplate } from 'excel-bridge';

const template = fs.readFileSync('invoice-template.xlsx');
const invoice = fillTemplate(template, {
  customer: 'Acme Ltd',
  issued: new Date(2026, 11, 4),
  total: { formula: 'SUM(D8:D20)' },
  lines: [
    ['Laptop', 2, 999.99],
    ['Dock', 2, 149.5],
  ],
});
fs.writeFileSync('invoice.xlsx', invoice);
```

Las dos funciones reciben un `Uint8Array` o un `ArrayBuffer` y devuelven el archivo nuevo como `Uint8Array`. Pasa `{ maxPartBytes, maxTotalBytes }` como último argumento para cambiar los [límites del lector](../errors/).

## Marcadores

Escribe `{{nombre}}` en una celda de la plantilla. Los espacios dentro de las llaves se ignoran, así que `{{ nombre }}` también funciona. Los marcadores se buscan en cadenas compartidas, cadenas en línea y celdas de texto simple, en todas las hojas.

| La celda contiene | El valor | La celda pasa a ser |
| --- | --- | --- |
| Solo `{{total}}` | Un número, booleano, `{ formula }`, `{ error }` o `{ text }` | Ese valor con su tipo, y la celda conserva su estilo |
| Solo `{{issued}}` | Un `Date` | Un número de serie de fecha, y la celda conserva su estilo. El estilo debe tener un formato de número de fecha, o la llamada lanza `INVALID_INPUT` |
| Solo `{{note}}` | `null` o `undefined` | Una celda vacía con el mismo estilo |
| Solo `{{lines}}` | Un array 2D | Un bloque de celdas, descrito abajo |
| `Estimado {{customer}},` | Texto, un número, un booleano o `null` | Texto con el marcador sustituido. Los booleanos pasan a ser `TRUE` o `FALSE` y `null` queda vacío. Otros valores lanzan `INVALID_INPUT` |

Un marcador cuyo nombre no está en los datos se queda como está. El texto nuevo se escribe como cadena en línea, así que `xl/sharedStrings.xml` no se reescribe. Una celda de texto enriquecido con un marcador pasa a ser texto simple.

## Bloques de filas

Un array 2D cuyo marcador está solo en una celda rellena un bloque que empieza en esa celda. Las filas avanzan hacia abajo y las columnas hacia la derecha.

- Cada columna toma el estilo de la celda que está en la fila del marcador y en la misma columna, o el estilo del marcador si esa celda no existe. Da estilo a la primera fila del bloque en la plantilla, incluido un formato de fecha para las columnas de fechas.
- Por defecto el bloque sobrescribe las celdas que tiene debajo, así que deja suficientes filas vacías debajo. Pasa `{ insertRows: true }` para que inserte filas, como explica la sección siguiente.
- Dos marcadores que rellenarían la misma celda lanzan `INVALID_INPUT`.
- Un array vacío vacía la celda del marcador.

## Repite una fila de plantilla

Pasa `{ insertRows: true }` y un bloque hace crecer la hoja en lugar de sobrescribirla. La fila del marcador pasa a ser una fila de plantilla: un bloque de N filas la rellena a ella y a N - 1 copias insertadas justo debajo, y el resto de la hoja baja.

```ts title="grow.ts"
import { ExcelWriter, fillTemplate, parseExcel } from 'excel-bridge';

const template = new ExcelWriter().createWorkbookBuffer([
  {
    data: [
      ['Item', 'Qty', 'Price', 'Total'],
      ['{{lines}}', null, null, { formula: 'B2*C2' }],
      ['Total', null, null, { formula: 'SUM(D2:D2)' }],
    ],
    styles: { '1-2': { numberFormat: '#,##0.00', background: '#FFF2CC' } },
    options: { name: 'Invoice' },
  },
]);

const invoice = fillTemplate(
  template,
  {
    lines: [
      ['Laptop', 2, 999.99],
      ['Dock', 2, 149.5],
      ['Cable', 5, 9.9],
    ],
  },
  { insertRows: true }
);
const rows = parseExcel(invoice).sheets[0].data;
console.log(rows[3][3].formula, rows[4][3].formula);
```

El ejemplo imprime `B4*C4 SUM(D2:D4)`: la copia de `B2*C2` lee su propia fila, y el total bajo las líneas ahora abarca las tres.

Cada fila insertada es una copia de la fila de plantilla:

- Sus celdas conservan sus estilos, y se copian la altura de la fila y los demás ajustes de fila.
- El texto y los números que ningún marcador sustituye se copian tal cual.
- Una fórmula se mueve a su fila, como al rellenar hacia abajo: `B2*C2` pasa a ser `B3*C3`. La copia no tiene valor guardado hasta que Excel recalcula.
- Un rango combinado dentro de la fila de plantilla se copia en cada fila nueva.
- Los demás marcadores de la fila de plantilla se rellenan en cada copia. Dos bloques en la misma fila la hacen crecer juntos, hasta el largo del mayor; el bloque más corto deja vacía la celda de su marcador en las filas de más.

Las filas de abajo bajan, y todo lo que apunta a ellas las sigue: las fórmulas de todas las hojas, las celdas combinadas, los formatos condicionales, las validaciones de datos, los hipervínculos, el autofiltro, los saltos de página, los nombres definidos y el área de impresión, las notas, las tablas de Excel, los orígenes de las cachés de tablas dinámicas, las series de los gráficos, y las imágenes y los gráficos anclados bajo la fila de plantilla.

Un rango que abarca la fila de plantilla crece para abarcar sus copias. `SUM(D2:D2)` pasa a ser `SUM(D2:D4)`, y lo mismo ocurre con una tabla de Excel, una serie de un gráfico, una validación o un formato condicional sobre la fila de plantilla y el área de impresión. Esto difiere de Insertar en Excel, que no toca un rango que termina justo encima de las filas insertadas. Una referencia a una sola celda de la fila de plantilla se queda en ella, y las fórmulas dentro de la fila de plantilla no crecen, así que un total acumulado como `SUM($D$2:D2)` sigue siendo un total acumulado.

Una fórmula compartida sigue compartida cuando cada celda sigue leyendo las mismas celdas tras el movimiento. Si no, cada celda recibe su propia fórmula.

> [!LIMIT]
> Un bloque de una fila no inserta nada, y un bloque vacío solo vacía la celda de su marcador: la fila de plantilla se queda. Los hipervínculos de la fila de plantilla no se copian. Una fórmula matricial sobre varias celdas o una tabla de datos en la fila de plantilla lanza `UNSUPPORTED`, y las filas que pasarían de la fila 1.048.576 lanzan `INVALID_INPUT`. Las referencias a otros libros y las referencias 3D como `Jan:Dec!A1` no cambian. Los valores en caché de los gráficos y las tablas dinámicas se conservan tal cual, y los valores que pasas, como una `{ formula }`, se escriben exactamente como los das.

## Cambia celdas directamente

`patchWorkbook` cambia celdas por nombre de hoja y referencia A1. No necesita marcadores.

```ts title="patch.ts"
import fs from 'node:fs';
import { parseExcel, patchWorkbook } from 'excel-bridge';

const patched = patchWorkbook(fs.readFileSync('sales.xlsx'), [
  { sheet: 'Sales', cell: 'B2', value: 42 },
  { sheet: 'Sales', cell: 'C2', value: { formula: 'B2*2' } },
  { sheet: 'Sales', cell: 'A5', value: 'Checked' },
]);
fs.writeFileSync('sales-checked.xlsx', patched);
console.log(parseExcel(patched).sheets[0].data[1][1].value);
```

Una celda existente conserva su estilo. Una celda que no existe se crea en su fila, en orden de columna, y la fila se crea en orden de fila si hace falta. Una celda nueva no tiene estilo, así que un `Date` solo puede ir en una celda existente con formato de fecha. Cuando dos cambios nombran la misma celda, gana el último. Un nombre de hoja que no existe lanza `INVALID_INPUT`.

Un cambio `{ sheet, duplicateRow, count? }` copia una fila debajo de sí misma `count` veces (una por defecto), con las mismas reglas que un [bloque que crece](#repite-una-fila-de-plantilla). `duplicateRow` es el número de fila que muestra Excel, desde 1. Los cambios se aplican en orden, así que un cambio de celda posterior se refiere a la hoja tal como queda tras la copia.

```ts title="duplicate.ts"
import fs from 'node:fs';
import { parseExcel, patchWorkbook } from 'excel-bridge';

const patched = patchWorkbook(fs.readFileSync('sales.xlsx'), [
  { sheet: 'Sales', duplicateRow: 2, count: 2 },
  { sheet: 'Sales', cell: 'A3', value: 'b' },
  { sheet: 'Sales', cell: 'A4', value: 'c' },
]);
console.log(parseExcel(patched).sheets[0].data.map(row => row[0].value));
```

## Inserta y elimina filas y columnas

`patchWorkbook` también acepta cambios que insertan o eliminan filas y columnas enteras, como Insertar y Eliminar de Excel:

| Cambio | Efecto |
| --- | --- |
| `{ sheet, insertRows, count?, copyStyle? }` | Inserta `count` filas vacías (una por defecto) en la fila `insertRows`, contando desde 1, y mueve esa fila y las de debajo hacia abajo. Con `copyStyle: true` las filas nuevas toman el alto, el estilo de fila y los estilos de celda de la fila de arriba, como "Mismo formato que la de arriba" de Excel, sin valores. |
| `{ sheet, deleteRows, count? }` | Elimina `count` filas desde la fila `deleteRows` y sube las filas de debajo. |
| `{ sheet, insertColumns, count? }` | Inserta `count` columnas vacías en la columna `insertColumns`, una letra como `'C'`, y mueve esa columna y las de su derecha. |
| `{ sheet, deleteColumns, count? }` | Elimina `count` columnas desde la columna `deleteColumns`. |

```ts title="lines.ts"
import fs from 'node:fs';
import { parseExcel, patchWorkbook } from 'excel-bridge';

const patched = patchWorkbook(fs.readFileSync('sales.xlsx'), [
  { sheet: 'Sales', insertRows: 2, count: 2, copyStyle: true },
  { sheet: 'Sales', cell: 'A2', value: 'nuevo' },
  { sheet: 'Sales', insertColumns: 'B' },
  { sheet: 'Sales', deleteRows: 3 },
]);
console.log(parseExcel(patched).sheets[0].data.map(row => row.map(cell => cell.value)));
```

Todo lo que apunta a las celdas movidas las sigue, como en una [fila repetida](#repite-una-fila-de-plantilla): las fórmulas de todas las hojas, los rangos de fórmulas compartidas y matriciales, la dimensión, las celdas combinadas, los formatos condicionales y las validaciones de datos (con sus versiones de Excel 2010 y los minigráficos), los hipervínculos, el autofiltro y su orden, los rangos protegidos, los errores ignorados, los saltos de página, los nombres definidos y el área de impresión, las tablas de Excel con sus fórmulas, las imágenes y los gráficos, las notas, los comentarios en hilo, las series de los gráficos y los orígenes de las cachés de tablas dinámicas. Los cambios de columnas también mueven los anchos de `<cols>` y los filtros por columna del autofiltro.

Los rangos siguen las reglas de Excel:

- **Insertar** dentro de un rango lo agranda, así que `SUM(B2:B9)` pasa a `SUM(B2:B11)` tras insertar dos filas en la fila 5. Un rango que termina justo encima de las filas insertadas, o justo a la izquierda de las columnas insertadas, se queda igual. Un tramo de anchos de columna dentro del que caen las columnas nuevas también crece, así que toman su ancho.
- **Eliminar** encoge un rango y descarta lo que vivía solo en las líneas eliminadas: sus celdas, celdas combinadas, formatos condicionales, validaciones, hipervínculos, notas y comentarios en hilo, rangos protegidos, saltos de página y minigráficos. Una referencia a una celda eliminada pasa a `#REF!`, en una fórmula, un nombre definido o una serie de gráfico. Un rango combinado que se reduce a una celda se elimina.
- **Un formato condicional o una validación** que pierde su primera fila o columna mantiene su fórmula apuntando a las mismas celdas relativas.
- **Las imágenes y los gráficos** se mueven con sus celdas. Uno cuyas filas o columnas se eliminan todas se reduce a tamaño cero en el borde, como en Excel; uno configurado para moverse sin cambiar de tamaño conserva su tamaño; uno con posición absoluta se queda donde está.
- **Una fórmula compartida** cuya primera celda se elimina pasa a ser una fórmula por celda.

> [!LIMIT]
> Un cambio que cortaría la fila de encabezado o de totales de una tabla de Excel, la dejaría sin fila de cuerpo, insertaría o eliminaría columnas dentro de ella, o la eliminaría entera lanza `INVALID_INPUT`, como en `Workbook`: quita la tabla de la plantilla antes o edita alrededor. Partir una fórmula matricial o una tabla de datos sobre varias celdas lanza `UNSUPPORTED`, y las celdas que pasarían de la fila 1.048.576 o de la columna XFD lanzan `INVALID_INPUT`. `copyStyle` copia solo la fila de arriba, y las columnas insertadas solo toman el ancho de un tramo dentro del que caen. Las relaciones de los hipervínculos eliminados se quedan, sin uso, en la parte de relaciones de la hoja.

## Qué cambia en el archivo

- Solo se reescriben las hojas con cambios, y solo cambian los elementos `<c>` y `<row>` editados. Todo lo demás en esas hojas, incluidos los elementos que esta biblioteca no conoce, se queda byte a byte.
- Cuando se insertan o eliminan filas o columnas, también se reescriben las celdas que vienen después y los rangos y partes que enumeran [Repite una fila de plantilla](#repite-una-fila-de-plantilla) e [Inserta y elimina filas y columnas](#inserta-y-elimina-filas-y-columnas). Una hoja que nunca nombra la hoja editada se queda como está.
- `xl/workbook.xml` recibe `fullCalcOnLoad="1"` en `<calcPr>`, así que Excel recalcula todas las fórmulas al abrir el archivo.
- `xl/calcChain.xml` se elimina, junto con su entrada en `[Content_Types].xml` y su relación en `xl/_rels/workbook.xml.rels`. Excel lo reconstruye.
- Todas las demás partes se copian con el mismo contenido. El zip se escribe de nuevo, así que los bytes comprimidos y las marcas de tiempo cambian.
- Una fórmula que fijas no tiene valor guardado salvo que le des un `result`. Las demás fórmulas conservan el valor que guardó el archivo hasta que Excel recalcula.
- Cuando ningún marcador coincide, no se edita nada y todas las partes conservan su contenido.

> [!LIMIT]
> Una celda que contiene una fórmula compartida que usan otras celdas, o que está dentro de una fórmula matricial o de una tabla de datos, lanza `UNSUPPORTED`, porque editarla rompería esas fórmulas. Una celda que solo sigue una fórmula compartida se puede editar y pasa a ser un valor simple.

> [!NOTE]
> En CI no se abre el resultado en Excel. Las pruebas comprueban que cada parte reescrita es XML bien formado y que `parseExcel` lee el resultado.
