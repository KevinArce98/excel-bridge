---
title: Agrega reglas
description: Formato condicional que reacciona a valores y fórmulas, y validación de datos que limita lo que las personas pueden escribir.
group: Guía
groupOrder: 2
order: 4
---

# Agrega reglas

Dos funciones cambian el comportamiento de una hoja después de escribirla: el formato condicional cambia el estilo de las celdas según lo que contienen, y la validación de datos limita lo que se puede escribir en ellas.

## Formato condicional

Agrega `conditionalFormats` a una hoja para resaltar celdas por valor, por fórmula, con una escala de color, con barras de datos o con iconos.

```ts title="conditional-formats.ts"
import { ExcelWriter } from 'excel-bridge';
import type { ConditionalFormat } from 'excel-bridge';

const conditionalFormats: ConditionalFormat[] = [
  {
    type: 'cellValue',
    range: 'C2:C4',
    operator: 'lessThan',
    value: 10,
    style: { background: '#FFC7CE', color: '#9C0006' },
  },
  {
    type: 'expression',
    range: 'A2:D4',
    formula: '$D2="Out of Stock"',
    style: { background: '#FFE6E6', bold: true },
  },
  {
    type: 'colorScale',
    range: 'B2:B4',
    colors: ['#F8696B', '#FFEB84', '#63BE7B'],
  },
];

const bytes = new ExcelWriter().createWorkbookBuffer([
  {
    data: [
      ['Product', 'Price', 'Stock', 'Status'],
      ['Laptop', 999.99, 15, 'Available'],
      ['Mouse', 29.99, 5, 'Low Stock'],
      ['Keyboard', 79.99, 0, 'Out of Stock'],
    ],
    conditionalFormats,
  },
]);
```

| Tipo | Campos | Qué hace |
| --- | --- | --- |
| `cellValue` | `operator`, `value`, `value2?`, `style` | Compara cada celda con un valor. `between` y `notBetween` usan `value2`. Un número o un texto se compara tal cual; `{ formula: '$B$1' }` compara con una celda o una fórmula. |
| `expression` | `formula`, `style` | Aplica estilo al rango donde la fórmula es verdadera. |
| `colorScale` | `colors` (dos o tres) | Sombrea los números desde el valor más bajo hasta el más alto. |
| `dataBar` | `color?`, `min?`, `max?`, `showValue?` y las [opciones de Excel 2010](#barras-de-datos-y-conjuntos-de-iconos-de-excel-2010) | Dibuja una barra en cada celda, con una longitud según el valor entre `min` y `max`. |
| `iconSet` | `iconSet`, `thresholds?`, `reverse?`, `showValue?`, `icons?` | Muestra un icono según la franja en la que cae cada valor. |

Los operadores son `greaterThan`, `greaterThanOrEqual`, `lessThan`, `lessThanOrEqual`, `equal`, `notEqual`, `between` y `notBetween`. El `style` de una regla acepta `background`, `color`, `bold` e `italic`.

### Barras de datos y conjuntos de iconos

```ts title="bars-and-icons.ts"
import type { ConditionalFormat } from 'excel-bridge';

const rules: ConditionalFormat[] = [
  { type: 'dataBar', range: 'B2:B20', color: '#63BE7B' },
  {
    type: 'dataBar',
    range: 'C2:C20',
    min: { type: 'num', value: 0 },
    max: { type: 'percentile', value: 90 },
    showValue: false,
  },
  { type: 'iconSet', range: 'D2:D20', iconSet: '3Arrows' },
  {
    type: 'iconSet',
    range: 'E2:E20',
    iconSet: '4Rating',
    reverse: true,
    thresholds: [
      { type: 'num', value: 0 },
      { type: 'num', value: 2 },
      { type: 'num', value: 3 },
      { type: 'formula', value: '$H$1' },
    ],
  },
];
```

- **Los umbrales** son `{ type: 'min' }`, `{ type: 'max' }` o `{ type, value }` con `type` `num`, `percent`, `percentile` o `formula`. Un `value` de texto es una fórmula, como `'$H$1'`.
- **Las barras de datos** van de `min` (predeterminado `{ type: 'min' }`) a `max` (predeterminado `{ type: 'max' }`) en `color` (predeterminado `#638EC6`). `showValue: false` muestra solo la barra.
- **Los conjuntos de iconos** son `3Arrows`, `3ArrowsGray`, `3Flags`, `3TrafficLights1`, `3TrafficLights2`, `3Signs`, `3Symbols`, `3Symbols2`, `4Arrows`, `4ArrowsGray`, `4RedToBlack`, `4Rating`, `4TrafficLights`, `5Arrows`, `5ArrowsGray`, `5Rating` y `5Quarters`. `thresholds` tiene una entrada por icono, el primer número del nombre; la primera entrada es el piso de la franja más baja. Sin él, las franjas son porcentajes iguales, como 0, 33 y 67. `reverse` invierte el orden de los iconos.
- Los objetos simples se escriben en el formato de Excel 2007: una barra de datos tiene relleno degradado y no tiene eje para valores negativos. Las opciones de Excel 2010 de la siguiente sección necesitan `dataBar()` o `iconSet()`.

### Barras de datos y conjuntos de iconos de Excel 2010

`dataBar(range, options?)` e `iconSet(range, options)` crean las mismas reglas que los objetos de arriba y agregan las opciones que trajo Excel 2010: barras sólidas, bordes, valores negativos, dirección y longitud de la barra, los conjuntos `3Stars`, `3Triangles` y `5Boxes` y un icono elegido para cada franja. Como [`table()`](../notes-tables/#agrega-tablas-de-excel), cada función lleva el código que escribe sus opciones, así que un bundle que no las importa sigue igual de pequeño.

```ts title="excel-2010-rules.ts"
import { ExcelWriter, dataBar, iconSet } from 'excel-bridge';

const bytes = new ExcelWriter().createWorkbookBuffer([
  {
    data: [['Cambio', 'Nota', 'Tendencia'], [12, 3, 5], [-8, 1, -2], [4, 2, 0]],
    conditionalFormats: [
      dataBar('A2:A4', {
        color: '#5B9BD5',
        gradient: false,
        borderColor: '#1F4E79',
        negativeFillColor: '#C00000',
        axisPosition: 'middle',
        min: { type: 'autoMin' },
        max: { type: 'autoMax' },
      }),
      iconSet('B2:B4', { iconSet: '3Stars' }),
      iconSet('C2:C4', {
        iconSet: '3Arrows',
        icons: [
          { set: '3Arrows', index: 0 },
          { set: 'NoIcons', index: 0 },
          { set: '3Triangles', index: 2 },
        ],
      }),
    ],
  },
]);
```

| Opción | Valor | Efecto |
| --- | --- | --- |
| `gradient` | `boolean` | `false` rellena la barra con un color sólido. |
| `borderColor` | color | Dibuja un borde alrededor de la barra. |
| `negativeFillColor` | color | El color de la barra para valores negativos. Predeterminado rojo, `#FF0000`. |
| `negativeBorderColor` | color | El color del borde para valores negativos, junto con `borderColor`. Predeterminado rojo. |
| `axisColor` | color | El eje entre barras negativas y positivas. Predeterminado negro. |
| `axisPosition` | `'automatic'`, `'middle'` o `'none'` | Dónde va el eje: según los valores, en el centro de la celda o en ninguna parte, lo que dibuja las barras negativas como las positivas. Predeterminado `'automatic'`. |
| `direction` | `'context'`, `'leftToRight'` o `'rightToLeft'` | La dirección de las barras. Predeterminado `'context'`, la dirección de la hoja. |
| `minLength`, `maxLength` | números enteros, de 0 a 100 | La barra más corta y la más larga, en porcentaje del ancho de la celda. Predeterminados 10 y 90; las barras nuevas de Excel usan 0 y 100. |
| `min`, `max` | también `{ type: 'autoMin' }` y `{ type: 'autoMax' }` | El "Automático" de Excel: las barras empiezan en cero salvo que los valores bajen de cero. |
| `icons` | un `{ set, index }` por franja | El icono de cada franja: `index` cuenta desde 0 dentro de `set`, empezando por la franja más baja. `{ set: 'NoIcons', index: 0 }` no muestra ningún icono. |

- **Escritura:** la regla de 2007 se escribe como antes, con un enlace a la regla de Excel 2010 en la lista de extensiones de la hoja, como la escribe Excel. Un conjunto de iconos que solo tiene Excel 2010, o uno con `icons`, se escribe solo en la lista de extensiones. `showValue: false` es el "Mostrar solo el icono" o "Mostrar solo la barra" de Excel.
- **Los programas antiguos** que ignoran la lista de extensiones dibujan la regla de 2007: una barra degradada de `min` a `max`, y ninguna regla para los conjuntos de iconos nuevos.
- **Los objetos simples** con una de estas opciones, o con un conjunto de iconos de Excel 2010, lanzan `INVALID_INPUT` en `ExcelWriter`: créalos con la función.
- **Errores:** un color no válido, una longitud fuera de 0 a 100, `minLength` mayor que `maxLength`, `negativeBorderColor` sin `borderColor`, `autoMax` como `min` o `autoMin` como `max`, o una entrada de `icons` con un conjunto desconocido o un índice después de su último icono lanzan `INVALID_INPUT`.

Pasa `formatExtensions: readFormatExtensions()` al lector para leer estas opciones de vuelta. Sin él, el lector devuelve la regla de 2007 de una barra de datos y omite una regla que solo está en la lista de extensiones.

```ts title="read-excel-2010-rules.ts"
import { ExcelWriter, dataBar, parseExcel, readFormatExtensions } from 'excel-bridge';

const bytes = new ExcelWriter().createWorkbookBuffer([
  { data: [[1], [2]], conditionalFormats: [dataBar('A1:A2', { gradient: false })] },
]);
const rules = parseExcel(bytes, { formatExtensions: readFormatExtensions() }).sheets[0]
  .conditionalFormats;
console.log(rules);
```

El lector omite los valores iguales a su predeterminado, lee un color negativo que sigue a la barra positiva como ese color y mantiene las reglas en orden de prioridad. Pasa las reglas que devuelve a `dataBar()` o `iconSet()` para escribirlas de nuevo; un [`Workbook`](../workbook/) cargado con `formatExtensions: workbookFormatExtensions()` lo hace por ti.

> [!LIMIT]
> Un `Workbook` conserva las reglas `cellValue`, `expression`, `colorScale`, `dataBar` e `iconSet` cuando carga un archivo y descarta todos los demás tipos de regla. Conserva las opciones de Excel 2010 de las barras de datos y los conjuntos de iconos con [`formatExtensions: workbookFormatExtensions()`](../workbook/#partes-opcionales), y si no, las guarda sin esas opciones. Las reglas guardadas solo en la lista de extensiones de Excel 2010 que no modela, como las que apuntan a otra hoja, se vuelven a escribir tal como estaban con `unknownParts: workbookUnknownParts()`. El [escritor de streaming](../streaming/) no escribe formatos condicionales.

## Validación de datos

Usa los constructores con tipos de `dataValidation` en lugar de escribir cadenas de reglas sin procesar. Cada uno devuelve un `CellValidation` para el arreglo `validations` de una hoja, o para `Workbook.addValidation`.

```ts title="validation.ts"
import { ExcelWriter, dataValidation } from 'excel-bridge';

const bytes = new ExcelWriter().createWorkbookBuffer([
  {
    data: [['Status', 'Priority', 'Score', 'Due']],
    validations: [
      dataValidation.list('A2:A100', ['Open', 'In Progress', 'Done']),
      dataValidation.wholeNumber('B2:B100', 'between', 1, 5),
      dataValidation.decimal('C2:C100', 'greaterThanOrEqual', 0),
      dataValidation.dateBetween('D2:D100', new Date(2024, 0, 1), new Date(2024, 11, 31)),
    ],
  },
]);
```

Los constructores son `list(range, values)`, `wholeNumber`, `decimal` y `textLength` (cada uno `(range, operator, value, value2?)`), y `dateBetween(range, start, end)`. Los operadores son los mismos ocho de arriba. `list` lanza un error cuando una opción contiene una coma, o cuando las opciones suman más de 255 caracteres, el límite de Excel para una lista en línea; pon esas opciones en celdas y pasa una fórmula de rango como `formula1: '$Z$1:$Z$80'`.

Las reglas de tipo `time` y `custom` se escriben a partir de objetos simples: `{ range, type: 'custom', formula1: 'ISNUMBER(A1)' }`.

> [!NOTE]
> Toda regla guardada se escribe para mostrar tanto el mensaje de entrada como el de error y para rechazar las entradas incorrectas. El texto de los mensajes y el estilo de error (detener, advertencia, información) no se escriben ni se conservan.
