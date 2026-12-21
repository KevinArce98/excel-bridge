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
| `dataBar` | `color?`, `min?`, `max?`, `showValue?` | Dibuja una barra en cada celda, con una longitud según el valor entre `min` y `max`. |
| `iconSet` | `iconSet`, `thresholds?`, `reverse?`, `showValue?` | Muestra un icono según la franja en la que cae cada valor. |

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
- Ambos se escriben en el formato de Excel 2007, sin las extensiones de Excel 2010: una barra de datos tiene relleno degradado y no tiene eje para valores negativos, y los conjuntos de iconos más nuevos, como `3Stars`, no están disponibles.

> [!LIMIT]
> Un `Workbook` conserva las reglas `cellValue`, `expression`, `colorScale`, `dataBar` e `iconSet` cuando carga un archivo y descarta todos los demás tipos de regla. El [escritor de streaming](../streaming/) no escribe formatos condicionales.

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
