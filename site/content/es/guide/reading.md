---
title: Lee un libro
description: Analiza un .xlsx, un .xlsb o un .xls antiguo desde un Buffer o un File en celdas con tipo, estilos y diseño, y maneja las filas que faltan.
group: Guía
groupOrder: 2
order: 5
---

# Lee un libro

`ExcelReader` convierte un `.xlsx` en objetos simples: cada hoja con sus celdas con tipo, sus estilos y su diseño. La lectura es síncrona para los bytes que ya tienes y asíncrona para un `File` del navegador.

```ts title="read.ts"
import fs from 'node:fs';
import { ExcelReader } from 'excel-bridge';

const reader = new ExcelReader();

const workbook = reader.parseFromBuffer(fs.readFileSync('data.xlsx'));

const [sheet] = workbook.sheets;
console.log(sheet.name, sheet.data.length);
```

En el navegador, pasa el `File` de un `<input type="file">` a `await reader.parseFromFile(file)`. `ExcelBridge.read(buffer)` y `parseExcel(buffer)` hacen lo mismo que `parseFromBuffer`.

## Las celdas se tipan con `type`

Cada celda tiene una de seis formas, que se distinguen por `type`. Comprueba `type` y TypeScript acota `value` por ti.

```ts title="narrow.ts"
import fs from 'node:fs';
import { ExcelReader } from 'excel-bridge';

const workbook = new ExcelReader().parseFromBuffer(fs.readFileSync('data.xlsx'));

workbook.sheets[0].data.forEach(row => {
  row.forEach(cell => {
    switch (cell.type) {
      case 'number':
        console.log(cell.coordinate, cell.value.toFixed(2));
        break;
      case 'date':
        console.log(cell.coordinate, cell.value.toISOString());
        break;
      case 'error':
        console.log(cell.coordinate, 'error', cell.value);
        break;
      case 'empty':
        break;
      default:
        console.log(cell.coordinate, cell.value);
    }
  });
});
```

| `type` | `value` | Notas |
| --- | --- | --- |
| `'string'` | `string` | Los escapes como `_x000D_` se decodifican. Una celda `t="d"` que no es una de las formas de fecha ISO de abajo se lee como su texto. El texto enriquecido se lee como su texto unido, con los tramos en `richText`. |
| `'number'` | `number` | |
| `'boolean'` | `boolean` | |
| `'date'` | `Date` | Una celda cuyo formato de número es de fecha, o una celda `t="d"` escrita como `YYYY-MM-DD` o `YYYY-MM-DDTHH:MM:SS` con fracción opcional y una `Z` final. Hora local de reloj: se ignora la `Z`. Una fecha con desfase como `+05:30`, o con un espacio en lugar de `T`, se lee como texto, igual que la muestra Excel. Se leen los dos sistemas de fechas (1900 y 1904). |
| `'error'` | `string` | El texto del error, como `#DIV/0!`. |
| `'empty'` | `null` | Una celda con estilo pero sin valor, o relleno de un hueco entre celdas de una fila. |

Cada celda también tiene `coordinate` (`"B2"`), `rowIndex` y `columnIndex`, ambos base cero. Una celda con fórmula guarda su fórmula en `formula`, sin el `=` inicial, y su valor en caché en `value`. Una fórmula sin valor en caché es una celda `'empty'` con una `formula`.

## Las filas se indexan por posición

`sheet.data` se indexa por la posición de la fila en la hoja, así que `sheet.data[4]` es la fila 5. Las filas que no están en el archivo son huecos en el arreglo.

```ts title="holes.ts"
import fs from 'node:fs';
import { ExcelReader } from 'excel-bridge';

const workbook = new ExcelReader().parseFromBuffer(fs.readFileSync('data.xlsx'));
const { data } = workbook.sheets[0];

data.forEach((row, index) => console.log(index + 1, row.length));

for (const row of data) {
  if (!row) continue;
  console.log(row.map(cell => cell.value).join(' | '));
}
```

> [!NOTE]
> `forEach`, `map` y `Object.values` omiten los huecos. Un bucle `for...of` visita cada índice y produce `undefined` en un hueco, así que añade una cláusula de guarda. `data.length` es la última fila más uno.

## Estilos, combinaciones y diseño

Además de las celdas, un `ParsedSheet` expone lo que el archivo dice sobre la hoja.

```ts title="sheet-details.ts"
import fs from 'node:fs';
import { ExcelReader } from 'excel-bridge';

const { sheets, metadata } = new ExcelReader().parseFromBuffer(fs.readFileSync('data.xlsx'));
const sheet = sheets[0];

sheet.name;
sheet.state;
sheet.styles;
sheet.mergeCells;
sheet.freezePane;
sheet.columnWidths;
sheet.rowHeights;
sheet.hiddenRows;
sheet.hiddenColumns;
sheet.validations;
sheet.conditionalFormats;
sheet.autoFilter;
sheet.hyperlinks;
sheet.rowOutlineLevels;
sheet.columnOutlineLevels;
sheet.view;
sheet.pageSetup;
sheet.notes;
sheet.tables;
sheet.pivotTables;
sheet.threadedComments;
sheet.protection;
metadata.creator;
```

- **`state`** es `'hidden'` o `'veryHidden'` para una hoja oculta, y `undefined` en caso contrario.
- **`styles`** asocia `"row-col"` con un `CellStyle`, el mismo tipo que recibe el escritor. En un estilo leído, `border` es `true` para un recuadro negro delgado en los cuatro lados y, en cualquier otro caso, un objeto con una entrada `{ style, color? }` por cada lado que tiene línea. Los formatos de número personalizados e integrados se leen como su código de formato, así que el formato de porcentaje de Excel se lee como `'0.00%'`; la fecha corta integrada no da `numberFormat`, porque la celda es un `Date`.
- **Los colores** de fuentes, rellenos, bordes, formatos condicionales y pestañas son cadenas `#RRGGBB`. Los colores RGB se devuelven tal como están guardados. Los colores indexados salen de la paleta de 64 colores de Excel, o de la paleta propia del archivo cuando la tiene. Los colores del tema salen de la parte del tema del archivo, `xl/theme/theme1.xml`. Un `tint` oscurece o aclara el color con la fórmula que da el formato de archivo, que puede diferir un poco de lo que muestra Excel. Un color automático, o un color del tema en un archivo sin parte de tema, se omite, y una línea de borde sin color es negra.
- **`images`** aparece solo cuando lo pides con `readImages()`. Consulta [Lee imágenes](../images/#lee-imagenes).
- **`charts`** aparece solo cuando lo pides con `readCharts()`: el tipo de cada gráfico, los rangos de sus series, el título, la leyenda y los ejes, en la forma que recibe `chart()`, o `{ type: 'unknown' }` con su lugar para un gráfico que no modela. Consulta [Lee gráficos](../charts/#lee-graficos).
- **`rowHeights`, `hiddenRows` y `hiddenColumns`** aparecen solo en los archivos que los tienen.
- **`hyperlinks`** se devuelven tal como están guardados, sea cual sea su esquema. Comprueba `url` antes de mostrarlo como un `<a href>`.
- **`rowOutlineLevels`, `columnOutlineLevels`, `view` y `pageSetup`** usan las mismas formas que el escritor, descritas en [Define el diseño de las hojas](../layout/), y aparecen solo cuando el archivo los define. Los valores predeterminados de Excel, como la orientación vertical o el zoom al 100 %, se omiten.
- **Los nombres definidos** están en el libro: `parseExcel(bytes).definedNames` enumera `{ name, refersTo, sheet?, hidden? }`. Las áreas y los títulos de impresión están en el `pageSetup` de cada hoja.
- **`notes`, `tables` y `protection`** usan las formas descritas en [Notas, tablas y protección](../notes-tables/). Aparecen solo cuando pasas `readNotes()`, `readTables()` o `readProtection()` y el archivo los tiene; consulta [Lee notas, tablas y protección](../notes-tables/#lee-notas-tablas-y-proteccion). La protección del libro está en `parseExcel(bytes, { protection: readProtection() }).protection`.
- **`pivotTables` y `threadedComments`** aparecen solo cuando pasas `readPivotTables()` o `readThreadedComments()` y el archivo los tiene. Sus formas están en [Lee tablas dinámicas y comentarios encadenados](../pivots-comments/#lee-tablas-dinamicas-y-comentarios-encadenados).
- **`date1904`** es `true` en el libro cuando el archivo usa el sistema de fechas de 1904. Las celdas de fecha ya vienen convertidas, así que solo lo necesitas para convertir tú mismo un número de serie en fecha.

## Lee un archivo grande fila por fila

`streamSheetRows` lee una hoja fila por fila. Mantiene en memoria las cadenas compartidas y la fila actual, no todo el XML de la hoja ni un `ParsedSheet`, así que una hoja de un millón de filas se lee con una cantidad de memoria estable.

```ts title="stream-rows.ts"
import fs from 'node:fs';
import { streamSheetRows } from 'excel-bridge';

const blob = await fs.openAsBlob('data.xlsx');

let numbers = 0;
for await (const row of streamSheetRows(blob, { sheet: 0 })) {
  numbers += row.cells.filter(cell => cell.type === 'number').length;
}
console.log(numbers);
```

- **La entrada** es un `Uint8Array`, un `ArrayBuffer` o un `Blob`, que el lector lee en cualquier orden, o un stream de una sola pasada, que se describe más abajo. Un `File` del navegador es un `Blob`. En Node.js, `fs.openAsBlob(path)` lee el archivo del disco por partes en lugar de cargarlo completo.
- **`sheet`** es el nombre de una hoja o una posición desde 0, y por defecto es la primera hoja. Un nombre que no está en el libro lanza un error `INVALID_INPUT` que enumera los nombres de las hojas.
- **Cada fila** es `{ index, cells }`. `index` es la posición de la fila desde 0. `cells` es un `ParsedRow` con las celdas que lee `parseExcel`, rellenado con celdas `empty`. Las filas sin celdas se omiten, así que usa `index` para encontrar huecos.
- **Valores, y estilos si los pides.** Las fechas, las fórmulas, las fórmulas compartidas y los valores de error se leen igual que con `ExcelReader`. Los estilos de las celdas y el diseño de las filas se leen cuando los pides, como se explica abajo. Las combinaciones, las validaciones, los formatos condicionales, los hipervínculos, el diseño de las columnas y las imágenes no se leen.
- **`maxPartBytes`** (256 MiB por defecto) limita cada parte que se lee completa, como `xl/styles.xml`, y cada fila. No hay límite de celdas.
- **Detente antes** con `break`. El resto de la hoja no se lee.

Los directorios ZIP64 se leen desde bytes, un `Blob` y un stream de una sola pasada. No se ha probado un archivo de más de 4 GB.

### Estilos y diseño de las filas

Pasa `styles: readStreamStyles()` para dar a cada celda su `style`, y `rowLayout: true` para dar a cada fila su alto, su indicador de oculta y su nivel de esquema.

```ts title="stream-styles.ts"
import fs from 'node:fs';
import { readStreamStyles, streamSheetRows } from 'excel-bridge';

const blob = await fs.openAsBlob('data.xlsx');

let bold = 0;
let hidden = 0;
for await (const row of streamSheetRows(blob, { styles: readStreamStyles(), rowLayout: true })) {
  bold += row.cells.filter(cell => cell.style?.bold).length;
  if (row.hidden) hidden += 1;
}
console.log(bold, hidden);
```

- **`style`** es el `CellStyle` que `ExcelReader` pone en `sheet.styles` para la celda, con los colores del tema e indexados convertidos a RGB. Cada celda recibe su propia copia, y una celda sin estilo no tiene ninguno. El decodificador de estilos solo entra en tu bundle cuando importas `readStreamStyles`.
- **`rowLayout: true`** agrega `height` (un alto personalizado en puntos), `hidden` y `outlineLevel` a las filas que los tienen, igual que `ExcelReader` los lee en `rowHeights`, `hiddenRows` y `rowOutlineLevels`. Una fila con diseño pero sin celdas también se devuelve, con `cells: []`.
- Sin estas opciones, las filas solo tienen `index` y `cells`, como antes.
- Desde un stream de una sola pasada, el lector también espera a `xl/theme/theme1.xml` cuando el archivo lo enumera, igual que espera a los estilos.

### Desde un stream de una sola pasada

`streamSheetRows` también acepta un `ReadableStream<Uint8Array>` web, como `response.body` de `fetch` o `file.stream()`, y un `AsyncIterable<Uint8Array>`, como `fs.createReadStream` en Node.js. Lee el stream una sola vez, de principio a fin, así que una descarga o una subida se lee mientras llega, sin guardarla antes.

```ts title="stream-from-file.ts"
import fs from 'node:fs';
import { streamSheetRows } from 'excel-bridge';

let rows = 0;
for await (const row of streamSheetRows(fs.createReadStream('data.xlsx'), { sheet: 'Sales' })) {
  rows = row.index + 1;
}
console.log(rows);
```

Para leer sus filas, el lector necesita `xl/workbook.xml` y sus relaciones, que dicen dónde está la hoja, y las cadenas compartidas y los estilos, que dan el texto y las fechas. Cada escritor coloca estas partes en un orden distinto, y el orden decide la memoria:

- **Las partes que necesita llegan antes que la hoja**, como las escribe hucre, y como las escribe `ExcelWriter` sin `sharedStrings`. Las filas fluyen a medida que llegan, con la misma memoria estable que desde un `Blob`.
- **La hoja llega antes que las partes que necesita**, como la escribe el escritor de streaming (antes de `xl/styles.xml`) y como la escribe ExcelJS (antes de `xl/sharedStrings.xml` y `xl/styles.xml`). El lector guarda los bytes comprimidos de la hoja hasta que llegan esas partes y luego la lee fila por fila, así que la memoria crece con el tamaño comprimido de la hoja.
- **Las demás hojas** se saltan sin guardarlas. Cuando llegan antes que `xl/workbook.xml`, porque ExcelJS y SheetJS lo escriben al final, el lector no puede saber cuál es la hoja que pediste, así que guarda cada hoja comprimida hasta que llega `xl/workbook.xml`.
- **`maxTotalBytes`** (512 MiB por defecto) limita los bytes comprimidos guardados a la vez, y `maxPartBytes` limita cada hoja guardada. Ambos lanzan un error `LIMIT_EXCEEDED`.
- **En cuanto termina la hoja**, el lector deja de leer del stream y lo cancela. También lo cancela cuando haces `break`.
- Se leen las entradas almacenadas y comprimidas con deflate, las entradas con descriptor de datos y las entradas ZIP64. Una entrada cifrada lanza un error `UNSUPPORTED`.

## Lee un archivo .xls antiguo

`parseXls` lee un libro de Excel 97-2003 (`.xls`, el formato BIFF8) y devuelve el mismo `ParsedWorkbook` que `parseExcel`, así que el código que usa las hojas no cambia. `detectSpreadsheetFormat` revisa un archivo y devuelve `'xlsx'`, `'xlsb'`, `'xls'`, `'ods'` o `'unknown'`, de modo que un mismo manejador de subidas acepta todos los formatos que la biblioteca lee. [`parseOds`](../import-export/#lee-y-escribe-opendocument-ods) lee un `.ods` de OpenDocument con la misma forma.

```ts title="read-any.ts"
import fs from 'node:fs';
import { detectSpreadsheetFormat, parseExcel, parseOds, parseXls } from 'excel-bridge';

const bytes = fs.readFileSync('data.xlsx');

const readers = { xls: parseXls, ods: parseOds, xlsx: parseExcel, unknown: parseExcel };
const workbook = readers[detectSpreadsheetFormat(bytes)](bytes);
console.log(workbook.sheets.map(sheet => sheet.name));
```

En el navegador, `await parseXlsFromFile(file)` lee un `File` o cualquier otro `Blob`. Las dos funciones aceptan los mismos límites que `ExcelReader`; `maxPartBytes` y `maxTotalBytes` limitan el tamaño del flujo del libro dentro del archivo.

- **Se lee:** los valores de las celdas, las fechas en los dos sistemas de fechas, los formatos de número (`numberFormat` es la única clave de `styles`), los rangos combinados, las hojas ocultas y muy ocultas, el ancho de las columnas, el alto de las filas, las filas y columnas ocultas, los niveles de esquema y los paneles inmovilizados.
- **Las fórmulas** se leen como texto en `formula`, junto a su valor en caché, igual que las devuelve `parseExcel`: operadores, números, texto, booleanos, errores, constantes de matriz, referencias, columnas y filas completas, referencias a otras hojas (`'My Data'!A1`, `Sheet1:Sheet3!A1`) y a otros libros (`'[1]Plan'!A1`), nombres definidos y todas las funciones integradas de Excel 97-2003. Una fórmula compartida se traslada a cada celda que la usa, y una fórmula de matriz se lee solo en su celda superior izquierda. Las funciones posteriores a Excel 2003 conservan el nombre que guarda el archivo, como `_xlfn.IFERROR`. Una fórmula que el lector no puede decodificar, como una tabla de datos, conserva su valor en caché sin `formula`.
- **No se lee:** fuentes, rellenos, bordes, alineación, validación de datos (`validations` queda vacío), formatos condicionales, hipervínculos, nombres definidos, comentarios, imágenes ni las propiedades del documento (`metadata` queda vacío). Las hojas de gráfico y las de macros se omiten. Una celda en blanco que solo tiene formato no aparece, así que una fila termina en su último valor.
- **No está soportado:** los libros de Excel 5.0/95 (BIFF5) y los archivos protegidos con contraseña lanzan un error `UNSUPPORTED`. Un `.xlsx` protegido con contraseña se guarda igual que un `.xls`, así que `detectSpreadsheetFormat` devuelve `'xls'` para él y `parseXls` lanza `UNSUPPORTED`. Los archivos de Excel 2.x a 4.x no se leen. Para los `.xlsb`, consulta [Lee un archivo .xlsb](#lee-un-archivo-xlsb).

`detectSpreadsheetFormat` revisa la firma y, en un ZIP, los tipos de contenido que declara su `[Content_Types].xml`: devuelve `'xlsb'` cuando una parte del archivo está declarada como libro binario, y `'xlsx'` para cualquier otro ZIP. Solo se descomprime esa parte. Un `.doc` de Word empieza igual que un `.xls`, y un `.docx` igual que un `.xlsx`; en ese caso el analizador lanza `INVALID_FILE`.

## Lee un archivo .xlsb

`parseXlsb` lee un libro binario de Excel (`.xlsb`, el formato binario que Excel 2007 y posteriores guardan como alternativa al `.xlsx`) y devuelve el mismo `ParsedWorkbook` que `parseExcel`. No necesita el lector de `.xlsx` ni el analizador XML, así que importarlo solo mantiene pequeño el bundle.

```ts title="read-xlsb.ts"
import fs from 'node:fs';
import { detectSpreadsheetFormat, parseExcel, parseXls, parseXlsb } from 'excel-bridge';

const bytes = fs.readFileSync('data.xlsx');
const format = detectSpreadsheetFormat(bytes);

const workbook =
  format === 'xlsb' ? parseXlsb(bytes) : format === 'xls' ? parseXls(bytes) : parseExcel(bytes);
console.log(workbook.sheets.map(sheet => sheet.name));
```

En el navegador, `await parseXlsbFromFile(file)` lee un `File` o cualquier otro `Blob`. Las dos funciones aceptan los mismos límites que `ExcelReader`: `maxPartBytes` y `maxTotalBytes` limitan las partes que se descomprimen del ZIP, `maxSheets` las hojas y `maxCells` las celdas, contando las celdas vacías que rellenan las filas. Cada registro se comprueba contra el tamaño de su parte, y uno dañado lanza `INVALID_FILE`.

- **Se lee:** los valores de las celdas (números, texto, booleanos y errores), las cadenas compartidas, las fechas en los dos sistemas de fechas, los formatos de número (`numberFormat` es la única clave de `styles`), los rangos combinados, las hojas ocultas y muy ocultas, el ancho de las columnas, el alto de las filas, las filas y columnas ocultas, los niveles de esquema y los paneles inmovilizados.
- **Las fórmulas** se leen como su valor en caché, sin `formula`. Un `.xlsb` guarda las fórmulas como tokens, y no se vuelven a convertir en texto.
- **El texto enriquecido** se lee como texto plano, sin los fragmentos de `richText`.
- **No se lee:** fuentes, rellenos, bordes, alineación, validación de datos (`validations` queda vacío), formatos condicionales, hipervínculos, nombres definidos, comentarios, imágenes, tablas ni las propiedades del documento (`metadata` queda vacío). Las hojas de gráfico, de macros y de diálogo se omiten. Una celda en blanco que solo tiene formato no aparece, así que una fila termina en su último valor.
- **No está soportado:** los archivos protegidos con contraseña, que se guardan igual que un `.xls`, así que `detectSpreadsheetFormat` devuelve `'xls'` para ellos.

`detectSpreadsheetFormat` revisa la firma y, en un ZIP, la primera entrada y los tipos de contenido declarados. Un `.doc` de Word empieza igual que un `.xls`, y un `.docx` o un texto de OpenDocument igual que un `.xlsx`; en ese caso el analizador lanza `INVALID_FILE`.

Para escribir un `.xls`, consulta [Escribe un archivo .xls antiguo](../import-export/#escribe-un-archivo-xls-antiguo).

## Límites para archivos que no creaste tú

`new ExcelReader({ maxCells, maxPartBytes, maxTotalBytes, maxSheets })` define límites para archivos que no creaste tú. Los límites de tamaño y `maxSheets` se comprueban antes de descomprimir las hojas. `maxCells` se comprueba mientras se analiza una hoja, después de descomprimir su XML, así que usa `maxPartBytes` para acotar la memoria. Consulta [Maneja errores y límites](../errors/).

## Filas como objetos

Para leer una tabla como un arreglo de objetos en lugar de celdas, consulta [Filas como objetos](../objects/).
