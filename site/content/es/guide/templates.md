---
title: Rellena una plantilla
description: Rellena marcadores o cambia celdas de un .xlsx existente y conserva sus imágenes, gráficos, tablas dinámicas, configuración de impresión y estilos.
group: Guía
groupOrder: 2
order: 7.5
---

# Rellena una plantilla

`fillTemplate` y `patchWorkbook` cambian valores de celdas en un `.xlsx` existente y copian sin cambios todas las demás partes del archivo. Una plantilla hecha en Excel conserva sus logotipos, gráficos, tablas dinámicas, comentarios, tablas de Excel, nombres definidos, configuración de impresión, temas, macros y estilos.

`Workbook` reconstruye el archivo a partir de lo que modela la biblioteca, así que descarta esas partes. Usa estas dos funciones cuando el archivo viene de un diseñador y debe quedar tal cual.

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
- El bloque sobrescribe las celdas que tiene debajo. No inserta filas, así que deja suficientes filas vacías debajo.
- Dos marcadores que rellenarían la misma celda lanzan `INVALID_INPUT`.
- Un array vacío vacía la celda del marcador.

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

## Qué cambia en el archivo

- Solo se reescriben las hojas con cambios, y solo cambian los elementos `<c>` y `<row>` editados. Todo lo demás en esas hojas, incluidos los elementos que esta biblioteca no conoce, se queda byte a byte.
- `xl/workbook.xml` recibe `fullCalcOnLoad="1"` en `<calcPr>`, así que Excel recalcula todas las fórmulas al abrir el archivo.
- `xl/calcChain.xml` se elimina, junto con su entrada en `[Content_Types].xml` y su relación en `xl/_rels/workbook.xml.rels`. Excel lo reconstruye.
- Todas las demás partes se copian con el mismo contenido. El zip se escribe de nuevo, así que los bytes comprimidos y las marcas de tiempo cambian.
- Una fórmula que fijas no tiene valor guardado salvo que le des un `result`. Las demás fórmulas conservan el valor que guardó el archivo hasta que Excel recalcula.
- Cuando ningún marcador coincide, no se edita nada y todas las partes conservan su contenido.

> [!LIMIT]
> Una celda que contiene una fórmula compartida que usan otras celdas, o que está dentro de una fórmula matricial o de una tabla de datos, lanza `UNSUPPORTED`, porque editarla rompería esas fórmulas. Una celda que solo sigue una fórmula compartida se puede editar y pasa a ser un valor simple.

> [!NOTE]
> En CI no se abre el resultado en Excel. Las pruebas comprueban que cada parte reescrita es XML bien formado y que `parseExcel` lee el resultado.
