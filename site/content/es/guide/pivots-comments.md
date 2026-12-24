---
title: Tablas dinámicas y comentarios encadenados
description: Agrega tablas dinámicas que resumen un rango del libro y comentarios encadenados de Excel 365 con respuestas, léelos y consérvalos en un Workbook.
group: Guía
groupOrder: 2
order: 4.8
---

# Tablas dinámicas y comentarios encadenados

`pivotTable()` y `threadedComment()` preparan una función para el escritor y llevan su código consigo, así que un bundle que no los importa queda igual de pequeño que antes. El lector devuelve cada una cuando pasas su helper de lectura, como muestra [Lee tablas dinámicas y comentarios encadenados](#lee-tablas-dinamicas-y-comentarios-encadenados), y un ciclo de ida y vuelta con [`Workbook`](../workbook/) las conserva cuando pasas su parte del libro.

```ts title="pivot-report.ts"
import { ExcelWriter, note, pivotTable, threadedComment } from 'excel-bridge';

const bytes = new ExcelWriter().createWorkbookBuffer([
  {
    data: [
      ['Region', 'Product', 'Year', 'Sales'],
      ['North', 'Laptop', 2024, 1200],
      ['South', 'Laptop', 2024, 900],
      ['North', 'Phone', 2025, 650],
      ['South', 'Phone', 2025, 700],
    ],
    options: { name: 'Data' },
  },
  {
    data: [],
    pivotTables: [
      pivotTable({
        name: 'SalesByRegion',
        source: 'Data!A1:D5',
        target: 'A3',
        rows: ['Region'],
        columns: ['Year'],
        filters: ['Product'],
        values: [{ field: 'Sales', summarize: 'sum', numberFormat: '#,##0' }],
      }),
    ],
    threadedComments: [
      threadedComment('H1', {
        author: 'Ana',
        text: '¿Esto incluye devoluciones?',
        replies: [{ author: 'Ben', text: 'No, las devoluciones están en su propia hoja.' }],
        resolved: true,
      }),
    ],
    notes: [note('H3', 'Cifras en EUR')],
    options: { name: 'Summary' },
  },
]);
```

## Agrega una tabla dinámica

`pivotTable(options)` agrega una tabla dinámica a la lista `pivotTables` de una hoja. Resume un rango de otra hoja, o de la misma, escrita en la misma llamada.

| Opción | Valor | Efecto |
| --- | --- | --- |
| `name` | `string` | Obligatorio. De 1 a 255 caracteres, único en su hoja. |
| `source` | `'Sheet!A1:D100'` | Obligatorio. Un rango de una hoja del libro, con el nombre de la hoja entre comillas simples cuando tiene espacios: `"'Sales 2024'!A1:D9"`. Su primera fila es el encabezado. |
| `target` | `'A3'` | Obligatorio. La celda superior izquierda de la tabla dinámica. |
| `rows` | `string[]` | Obligatorio, al menos un campo. Los campos que se listan hacia abajo a la izquierda, el exterior primero. |
| `columns` | `string[]` | Campos que se listan a lo ancho arriba, el exterior primero. |
| `values` | `PivotValueField[]` | Obligatorio, al menos uno. Lo que se resume. |
| `filters` | `string[]` | Campos que se muestran como filtros del informe sobre la tabla, en `(All)`. |
| `style` | `PivotStyleLight1`–`28`, `PivotStyleMedium1`–`28`, `PivotStyleDark1`–`28` | Predeterminado: `PivotStyleLight16`, el de Excel. |
| `showGrandTotals` | `boolean` | Predeterminado: `true`. `false` oculta la fila y la columna de total general. |

Un campo es una celda del encabezado del origen, nombrada por su texto exacto. Cada celda del encabezado tiene que ser texto, y dos encabezados no pueden compartir nombre, sin distinguir mayúsculas. Un campo va solo en una de `rows`, `columns` y `filters`, pero además puede resumirse en `values`.

Cada entrada de `values` es `{ field, summarize?, name?, numberFormat? }`:

- **`summarize`** es `sum` (el predeterminado), `count`, `average`, `max`, `min`, `product`, `countNums`, `stdDev`, `stdDevp`, `var` o `varp`, los nombres de Excel. `count` cuenta cada valor que no está en blanco, y `countNums` solo los números.
- **`name`** es el título. El predeterminado es el de Excel, como `Sum of Sales`. `count` y `countNums` usan los dos `Count of …`, así que ponle nombre a uno cuando uses ambos. Un título no puede repetir el de otro valor ni el nombre de un campo, sin distinguir mayúsculas, porque Excel rechaza los dos casos.
- **`numberFormat`** da formato a los valores resumidos, en las celdas y en la tabla dinámica, así que Excel lo conserva al actualizar.

### Cómo se acomoda la tabla

El escritor acomoda la tabla dinámica como lo hace Excel por defecto, en forma compacta:

- Los campos de fila comparten una columna, con el encabezado `Row Labels`. Un campo interior va sangrado bajo el exterior, y la fila del elemento exterior muestra su subtotal.
- Los campos de columna van a lo ancho arriba, bajo `Column Labels`. Un campo de columna exterior recibe una columna `Total` después de cada uno de sus elementos.
- Varios valores van uno al lado del otro, como el campo `Σ Values` de Excel puesto al final de las columnas.
- Los elementos se ordenan de menor a mayor: números y fechas, luego texto sin distinguir mayúsculas, luego `FALSE` y `TRUE`, luego errores, y los vacíos al final como `(blank)`. Un texto que solo cambia en mayúsculas es un solo elemento, como en Excel.
- Los filtros ocupan una fila cada uno desde `target` hacia abajo, con el campo y `(All)`. La tabla empieza dos filas debajo del último filtro.

El escritor calcula cada resumen y lo escribe, con las etiquetas, en las celdas de la hoja, así que los números están ahí para cualquier programa que lea el archivo. También guarda las filas del origen en la caché de la tabla dinámica y marca la caché para que se actualice al abrir el archivo, así que Excel vuelve a calcular la tabla desde el origen al cargarla.

Una suma, un promedio u otro resumen de un grupo que tiene un valor de error es ese error; `count` y `countNums` siguen contando. Un grupo cuyos valores están todos en blanco muestra una celda vacía, y un promedio o una varianza con muy pocos números muestra `#DIV/0!`.

> [!NOTE]
> Las celdas bajo una tabla dinámica le pertenecen. Deja el área vacía: el escritor lanza un error en lugar de sobrescribir un valor.

El escritor lanza `INVALID_INPUT`, en lugar de dejar que Excel repare el archivo, cuando:

- la hoja de origen no está en el libro, una celda del encabezado está vacía o no es texto, o dos encabezados comparten nombre,
- un campo no está en el encabezado, o aparece dos veces entre `rows`, `columns` y `filters`,
- el título de un valor repite otro título o el nombre de un campo,
- el área que necesita la tabla, filtros incluidos, tiene un valor, o se superpone con celdas combinadas, una tabla de Excel, el `autoFilter` de la hoja u otra tabla dinámica,
- dos tablas dinámicas de una hoja comparten nombre, o la tabla no cabe en la hoja.

No se escriben: las selecciones de los filtros (se muestran todos los elementos), los campos calculados, las fechas agrupadas, "Mostrar valores como", otros órdenes, las formas tabular y de esquema, ni los orígenes que son una tabla de Excel, un nombre definido o una conexión externa. El [escritor de streaming](../streaming/) no acepta tablas dinámicas.

## Agrega comentarios encadenados

`threadedComment(cell, options)` pone un hilo de comentarios de Excel 365 en una celda para la lista `threadedComments` de una hoja. Un hilo tiene un primer comentario y sus respuestas, y en Excel se le puede responder y marcar como resuelto.

| Opción | Valor | Efecto |
| --- | --- | --- |
| `author` | `string` | Obligatorio. El nombre que muestra Excel. |
| `text` | `string` | Obligatorio. Texto simple, de hasta 32,767 caracteres. |
| `date` | `Date` | Cuándo se escribió. Predeterminado: cuando se ejecuta `threadedComment()`. |
| `replies` | `{ author, text, date? }[]` | Las respuestas, en orden. Una respuesta sin `date` toma la del hilo. |
| `resolved` | `boolean` | Marca el hilo como resuelto. |

```ts title="comments.ts"
import { ExcelWriter, threadedComment } from 'excel-bridge';

const bytes = new ExcelWriter().createWorkbookBuffer([
  {
    data: [['Budget', 1200]],
    threadedComments: [
      threadedComment('B1', {
        author: 'Ana',
        text: '¿Podemos bajarlo?',
        date: new Date('2025-03-01T09:00:00Z'),
        replies: [{ author: 'Ben', text: 'Este trimestre no.' }],
      }),
    ],
  },
]);
```

- **Las personas** se escriben una vez para el libro, una por nombre de autor. Sus ids salen del nombre, así que los mismos nombres dan los mismos ids en cada archivo. No están vinculadas a ninguna cuenta.
- **Las fechas** se guardan hasta la centésima de segundo y en UTC.
- **Las versiones anteriores de Excel** ven en la celda una nota clásica que empieza con `[Threaded comment]` y lista el comentario y sus respuestas. El escritor la agrega para ellas, como hace Excel. En una hoja que también tiene [notas](../notes-tables/#agrega-notas), ambas van en la misma parte de comentarios.
- **Errores:** un rango en lugar de una celda, un hilo y una nota en la misma celda, dos hilos en una celda, un autor vacío o un texto de más de 32,767 caracteres lanza `INVALID_INPUT`.

No se escriben las menciones, el texto enriquecido dentro de un comentario ni los datos de cuenta de las personas.

## Lee tablas dinámicas y comentarios encadenados

El lector los deja fuera salvo que los pidas, así `ExcelReader` sigue siendo pequeño. Pasa `readPivotTables()` como `pivotTables` y `readThreadedComments()` como `threadedComments`.

```ts title="read-pivots-comments.ts"
import {
  ExcelWriter,
  parseExcel,
  pivotTable,
  readPivotTables,
  readThreadedComments,
  threadedComment,
} from 'excel-bridge';

const bytes = new ExcelWriter().createWorkbookBuffer([
  {
    data: [
      ['Item', 'Qty'],
      ['Laptop', 2],
      ['Phone', 5],
    ],
    options: { name: 'Stock' },
  },
  {
    data: [],
    pivotTables: [
      pivotTable({ name: 'Qty', source: 'Stock!A1:B3', target: 'A1', rows: ['Item'], values: [{ field: 'Qty' }] }),
    ],
    threadedComments: [threadedComment('D1', { author: 'Ana', text: 'Contado el lunes' })],
  },
]);

const sheet = parseExcel(bytes, {
  pivotTables: readPivotTables(),
  threadedComments: readThreadedComments(),
}).sheets[1];
console.log(sheet.pivotTables?.[0].range, sheet.threadedComments?.[0].author);
```

- **`sheet.pivotTables`** lista `{ name, source, target, rows, columns, values, filters, style?, showGrandTotals?, range }`, con el `summarize` y el `name` de cada valor completos y su `numberFormat` cuando lo tiene. `range` es el área que cubría la tabla cuando se guardó el archivo, filtros incluidos. Una tabla dinámica cuya caché no es un rango de una hoja se omite; una cuyo origen es una tabla de Excel o un nombre definido se lee con ese nombre como `source`. Las selecciones de los filtros, los campos calculados, los grupos y las opciones de diseño no se leen.
- **`sheet.threadedComments`** lista `{ cell, author, text, date?, replies?, resolved? }`, con cada respuesta como `{ author, text, date? }`. El autor es el nombre visible de la persona, o un string vacío cuando el archivo no lo indica.
- Con `readNotes()`, las notas `[Threaded comment]` que Excel escribe para las versiones anteriores quedan fuera de `sheet.notes`, así que cada comentario aparece una vez.

## Consérvalos en un Workbook

Pasa `pivotTables: workbookPivotTables()` y `threadedComments: workbookThreadedComments()` a `Workbook.create`, `fromBuffer` o `fromFile`, y el libro lee las tablas dinámicas y los comentarios encadenados al cargar un archivo y los vuelve a escribir al guardarlo. Usa `getPivotTables`, `addPivotTable` y `removePivotTable`, y `getThreadedComments`, `setThreadedComment` y `removeThreadedComment`, para cambiarlos. Sin su parte, un libro cargado descarta esa función, `addPivotTable` y `setThreadedComment` lanzan `INVALID_INPUT` y los métodos de lectura devuelven `[]`. Consulta [Partes opcionales](../workbook/#partes-opcionales).

```ts title="workbook-pivots.ts"
import { Workbook, workbookPivotTables, workbookThreadedComments } from 'excel-bridge';

const wb = Workbook.create({
  pivotTables: workbookPivotTables(),
  threadedComments: workbookThreadedComments(),
});
wb.addSheet('Data', [
  ['Region', 'Sales'],
  ['North', 1200],
  ['South', 900],
]);
wb.addSheet('Summary');
wb.addPivotTable('Summary', {
  name: 'ByRegion',
  source: 'Data!A1:B3',
  target: 'A1',
  rows: ['Region'],
  values: [{ field: 'Sales' }],
});
wb.setThreadedComment('Summary', 'D1', { author: 'Ana', text: 'Revisar South' });
const bytes = wb.toBuffer();
```

- Una tabla dinámica cargada se conserva cuando su origen es un rango de una hoja del libro cuyo encabezado tiene sus campos, y el escritor puede acomodarla en su lugar. Sus celdas se vacían al cargar el archivo, así que `getCellValue` devuelve `null` ahí, y se vuelven a escribir desde los datos de origen al guardar, así que los totales siguen tus cambios. Una tabla dinámica que el escritor no puede reconstruir se vuelve a escribir tal como estaba, con su caché, cuando el libro tiene `unknownParts: workbookUnknownParts()`, y se descarta sin esa parte, y entonces sus celdas quedan como valores simples. Las segmentaciones y escalas de tiempo de una tabla dinámica que el escritor reconstruye se descartan.
- Renombrar la hoja de origen actualiza `source`, y eliminarla elimina las tablas dinámicas que leen de ella. Insertar o eliminar filas y columnas mueve el rango de origen y el destino, y elimina una tabla dinámica cuyo rango de origen completo o cuya celda de destino se elimina.
- Los comentarios encadenados se mueven con sus celdas, como las notas. `setThreadedComment` reemplaza el hilo de esa celda, y lanza un error cuando la celda tiene una nota.
