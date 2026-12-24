---
title: Da estilo a las celdas
description: Color, fuentes, formatos de número, alineación, rotación, bordes por lado y diagonales, protección de celdas y texto enriquecido, con la fila y la columna como clave.
group: Guía
groupOrder: 2
order: 2
---

# Da estilo a las celdas

Dale a cualquier celda un relleno, una fuente, una alineación, un formato de número o un borde. Los estilos viven junto a los datos, con la clave `"<row>-<col>"` y índices que empiezan en cero, así que puedes construirlos a partir de los propios datos.

```ts title="header-row.ts"
import { ExcelWriter } from 'excel-bridge';
import type { ExcelData } from 'excel-bridge';

const header = { background: '#4472C4', bold: true, color: '#FFFFFF' };

const sheet: ExcelData = {
  data: [
    ['Product', 'Price', 'Stock', 'Status'],
    ['Laptop', 999.99, 15, 'Available'],
    ['Mouse', 29.99, 5, 'Low stock'],
    ['Keyboard', 79.99, 0, 'Out of stock'],
  ],
  styles: {
    '0-0': header,
    '0-1': header,
    '0-2': header,
    '0-3': header,
    '1-2': { background: '#E2EFDA', color: '#006100' },
    '2-2': { background: '#FFC7CE', color: '#9C0006' },
    '3-3': { background: '#FFE6E6', color: '#C00000' },
  },
  options: { name: 'Inventory', freezePane: { row: 1 }, autoWidth: true },
};

const bytes = new ExcelWriter().createWorkbookBuffer([sheet]);
```

> [!TIP]
> Anota la hoja como `ExcelData`. Sin eso, TypeScript amplía literales como `align: 'center'` a `string` y rechaza el objeto.

## Qué puede contener un estilo

| Propiedad | Valor | Efecto |
| --- | --- | --- |
| `background` | color | Relleno sólido. |
| `color` | color | Color de la fuente. |
| `bold`, `italic`, `underline`, `strike` | `boolean` | Peso, inclinación, subrayado y tachado de la fuente. |
| `fontSize` | `number` | Puntos. Predeterminado: 11. |
| `fontName` | `string` | Predeterminado: `Calibri`. |
| `align` | `'left' \| 'center' \| 'right'` | Alineación horizontal. |
| `verticalAlign` | `'top' \| 'middle' \| 'bottom'` | Alineación vertical. |
| `wrapText` | `boolean` | Ajusta el texto largo dentro de la celda. |
| `textRotation` | de `-90` a `90`, o `255` | Grados en sentido antihorario; `255` apila las letras en vertical. |
| `indent` | de `0` a `250` | Niveles de sangría. Excel los aplica con `align: 'left'` o `'right'`. |
| `shrinkToFit` | `boolean` | Reduce el texto hasta que quepa en el ancho de la columna. |
| `numberFormat` | código de formato | Por ejemplo `'#,##0.00'` o `'0%'`. |
| `border` | `boolean`, un estilo de línea o entradas por lado | Consulta [Bordes](#bordes). |
| `locked`, `hidden` | `boolean` | Protección de la celda, que se usa cuando la hoja está protegida: `locked: false` deja la celda editable y `hidden: true` oculta su fórmula. Consulta [Protege una hoja](../notes-tables/#protege-una-hoja). |

Los colores son hexadecimales: `#RGB`, `#RRGGBB` o `#AARRGGBB`, con o sin el `#`. Cualquier otro valor, como `red`, lanza un error en lugar de escribir un valor no válido. Lo mismo pasa con un `textRotation` o un `indent` fuera de su rango.

```ts title="invoice.ts"
import type { ExcelData } from 'excel-bridge';

const invoice: ExcelData = {
  data: [
    ['Invoice', 1250.5],
    ['Tax', 237.6],
  ],
  styles: {
    '0-0': { bold: true, italic: true, fontSize: 14, fontName: 'Arial', align: 'center', wrapText: true },
    '0-1': { numberFormat: '#,##0.00' },
    '1-1': { numberFormat: '#,##0.00', verticalAlign: 'middle' },
  },
};
```

## Las fechas también admiten estilos

Una celda `Date` usa el formato de fecha corta integrado. Dale a su estilo un `numberFormat` de fecha para mostrar la hora del día u otro formato. Un `numberFormat` que no es de fecha se ignora en una celda `Date`.

```ts title="dates.ts"
import type { ExcelData } from 'excel-bridge';

const events: ExcelData = {
  data: [['Launch', new Date(2024, 0, 15, 13, 45)]],
  styles: { '0-1': { bold: true, numberFormat: 'yyyy-mm-dd hh:mm' } },
};
```

> [!LIMIT]
> Un `Date` se escribe como hora local de reloj: `new Date(2024, 0, 15)` es el 15 de enero en cualquier zona horaria. Una fecha a medianoche UTC, como `new Date('2024-01-15')`, cae en el día anterior con desfases negativos, y una hora local que no existe (dentro de un salto por horario de verano) se adelanta.

## Bordes

`border: true` dibuja un recuadro negro delgado en los cuatro lados. Para cualquier otra cosa, pasa un estilo de línea, un par `{ style, color? }` o un objeto con una entrada por lado.

```ts title="borders.ts"
import type { ExcelData } from 'excel-bridge';

const report: ExcelData = {
  data: [
    ['Region', 'Revenue'],
    ['North', 1200],
    ['South', 480],
  ],
  styles: {
    '0-0': { bold: true, border: { bottom: 'medium' } },
    '0-1': { bold: true, border: { bottom: 'medium' } },
    '1-1': { border: { left: { style: 'thin', color: '#CCCCCC' } } },
    '2-0': { border: 'thin' },
    '2-1': { border: { top: 'thin', bottom: { style: 'double', color: '#CC0000' } } },
  },
};
```

- **Valores aceptados:** `true` o `false`; un estilo de línea para los cuatro lados; `{ style, color? }` para los cuatro lados; o `{ left?, right?, top?, bottom?, diagonal? }`, cada uno con un estilo de línea o `{ style, color? }`.
- **Estilos de línea (13):** `thin`, `medium`, `thick`, `dashed`, `dotted`, `double`, `hair`, `mediumDashed`, `dashDot`, `mediumDashDot`, `dashDotDot`, `mediumDashDotDot`, `slantDashDot`.
- **Colores:** `#RGB`, `#RRGGBB` o `#AARRGGBB`. Sin color, la línea es negra.
- **Errores:** un estilo de línea desconocido o un color como `red` lanza un error y nombra el valor.
- **Celdas combinadas:** el archivo guarda los bordes por celda, y el escritor no copia un borde a lo largo de un rango combinado. Define el lado en cada celda del borde y rellena los datos con `null` para que esas celdas existan. Un estilo en una celda más allá del final de su fila se ignora.

### Líneas diagonales

`diagonal` es la línea, y `diagonalUp` y `diagonalDown` indican hacia dónde va: hacia arriba desde la esquina inferior izquierda, hacia abajo desde la esquina superior izquierda, o en ambos sentidos para formar una cruz. Una celda tiene un solo estilo de línea diagonal, así que las dos direcciones lo comparten.

```ts title="diagonal.ts"
import type { ExcelData } from 'excel-bridge';

const grid: ExcelData = {
  data: [['', 'Q1', 'Q2']],
  styles: {
    '0-0': { border: { diagonal: { style: 'thin', color: '#808080' }, diagonalDown: true } },
    '0-1': { border: { bottom: 'thin', diagonal: 'dashed', diagonalUp: true, diagonalDown: true } },
  },
};
```

Un `diagonal` sin `diagonalUp` ni `diagonalDown`, o una dirección sin `diagonal`, lanza un error, porque Excel no dibujaría nada. Un estilo leído devuelve los mismos tres campos.

> [!LIMIT]
> No hay bordes dentro de los formatos condicionales.

## Texto enriquecido

Una celda puede tener texto con varias fuentes. Pasa `{ richText: [...] }` como valor, con un tramo por cada parte del texto.

```ts title="rich-text.ts"
import { ExcelWriter } from 'excel-bridge';

const bytes = new ExcelWriter().createWorkbookBuffer([
  {
    data: [
      [
        {
          richText: [
            { text: 'Status: ', bold: true },
            { text: 'late', color: '#C00000', italic: true },
            { text: ' (was on time)', strike: true, fontSize: 9 },
          ],
        },
      ],
    ],
  },
]);
```

- **Un tramo** es `{ text, bold?, italic?, underline?, strike?, color?, fontSize?, fontName? }`. Cada tramo lleva su propia fuente, así que define `fontName` y `fontSize` en los tramos cuando el estilo de la celda usa otra fuente.
- **Escritura:** los tramos se escriben en línea, o una sola vez en las cadenas compartidas con `sharedStrings: true`. El escritor de streaming también los escribe. Un tramo sin `text`, una lista vacía, un color no válido o un `fontSize` fuera de 1 a 409 lanza un error, y el texto unido tiene el límite de Excel de 32,767 caracteres.
- **Lectura:** el `value` de la celda es el texto unido, así que el código que lee cadenas sigue funcionando, y `richText` contiene los tramos. Un `Workbook` los conserva en un ciclo de ida y vuelta.
- **No soportado:** el resultado de una fórmula no puede ser texto enriquecido, y las [plantillas](../templates/) no aceptan valores de texto enriquecido.

## Formato condicional sin un estilo por celda

Resalta celdas por valor o por fórmula, o con una escala de color, usando [reglas](../rules/) en lugar de un estilo por celda.

## Formatos numéricos predefinidos

`NUMBER_FORMATS` reúne códigos de formato comunes, y `currencyFormat` construye un código de moneda con su parte negativa. Ambos son cadenas simples para `numberFormat`, y el empaquetador los descarta cuando no los importas.

```ts title="formats.ts"
import { NUMBER_FORMATS, currencyFormat } from 'excel-bridge';
import type { ExcelData } from 'excel-bridge';

const totals: ExcelData = {
  data: [[1250.5, 0.21, 1250.5]],
  styles: {
    '0-0': { numberFormat: NUMBER_FORMATS.thousandsDecimal },
    '0-1': { numberFormat: NUMBER_FORMATS.percent },
    '0-2': { numberFormat: currencyFormat('€', { symbolAfter: true, negativeInParentheses: true }) },
  },
};
```

Los predefinidos son `integer`, `decimal`, `thousands`, `thousandsDecimal`, `percent`, `percentDecimal`, `scientific`, `date`, `dateTime`, `time`, `duration` y `text`. `currencyFormat(symbol, { decimals?, symbolAfter?, negativeInParentheses? })` acepta de 0 a 10 decimales, 2 por defecto.
