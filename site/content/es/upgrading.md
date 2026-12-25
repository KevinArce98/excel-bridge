---
title: Actualización
description: Qué cambia entre las versiones de excel-bridge y qué hacer al respecto, de 1.x a 2.0 y en versiones anteriores.
group: Referencia
groupOrder: 3
order: 4
---

# Actualización

Notas sobre los cambios que pueden afectar al código escrito para una versión anterior. Las notas de la versión enumeran qué cambió; esta página dice qué hacer al respecto.

## De 3.0 a 3.1

La versión 3.1 no tiene dependencias en tiempo de ejecución: su propio código de ZIP y DEFLATE reemplaza a `fflate`. La API, los entornos compatibles y los códigos de error de los archivos válidos son los mismos, así que la mayor parte del código no necesita cambios.

### Si importas `fflate` por tu cuenta

excel-bridge ya no instala `fflate`. Si tu código lo importa sin incluirlo en tu propio `package.json`, ejecuta `npm install fflate`.

### Archivos que se leen de otra forma

- **`streamSheetRows` lee más archivos válidos.** Rechazaba con `INVALID_FILE` algunas hojas con un bloque DEFLATE muy largo, y lanzaba `UNSUPPORTED` ante un directorio ZIP64 en bytes o en un `Blob`. Ahora lee ambos.
- **Los archivos dañados se rechazan más a menudo.** Una parte que contiene más de su tamaño declarado, una parte truncada y un encabezado ZIP incorrecto ahora lanzan `INVALID_FILE`. 3.0 podía devolver una parte cortada, o cadenas vacías desde `streamSheetRows`.
- **Una parte sin comprimir cuenta su tamaño real.** Un ZIP que declara 0 bytes para una de ellas ya no evade `maxPartBytes` ni `maxTotalBytes`.
- **Los límites de tamaño se comprueban en todas las partes antes de descomprimir ninguna**, así que un archivo que está dañado y además es demasiado grande puede lanzar `LIMIT_EXCEEDED` donde 3.0 lanzaba `INVALID_FILE`.
- **El nombre de una parte sin la marca UTF-8 de ZIP** se lee como UTF-8 cuando es UTF-8 válido, y como Latin-1 en otro caso, en todos los lectores.

### Archivos que se escriben de otra forma

- **Los bytes comprimidos cambian**, así que una prueba que compara archivos completos o su hash necesita una nueva referencia. El XML de adentro es el mismo. Una hoja de 50,000 filas × 10 columnas pasa de 2.41 a 2.28 MiB. El texto libre sale hasta un 4% más grande, y una hoja con una sola columna de enteros, un 20% más grande.
- **65,535 partes o más lanzan `UNSUPPORTED`.**
- **Un reloj del sistema fuera de 1980 a 2107 ya no hace fallar a un escritor.** El archivo recibe la fecha más cercana que ZIP puede guardar.

### Tamaño

Tamaño del paquete, min+gzip, medido con la misma llamada a esbuild el 2026-12-25:

| Entrada | 3.0 | 3.1 |
| --- | ---: | ---: |
| `createExcelWorkbookStream` | 11.3 KB | 11.6 KB |
| `ExcelWriter` | 16.7 KB | 15.2 KB |
| `ExcelReader` | 14.4 KB | 14.4 KB |
| `streamSheetRows` | 11.3 KB | 11.4 KB |
| `Workbook` | 46.9 KB | 46.2 KB |
| `fillTemplate` | 22.0 KB | 21.3 KB |
| Todo | 152.3 KB | 150.2 KB |

Una aplicación que importa a la vez `excel-bridge` y `excel-bridge/sheetjs` crece unos 5 KB, porque cada entrada lleva su propia copia del código ZIP donde antes ambas compartían `fflate`.

## De 2.2 a 3.0

La versión 3.0 deja de admitir Node.js 20, necesita `CompressionStream` para el escritor de streaming, cambia un código de error, añade funciones y lee más partes de un archivo. Las versiones candidatas `2.3.0-rc.N` traían las mismas funciones; no hay versión 2.3.0. El código escrito para 2.2 sigue funcionando en Node.js 22.13 o posterior, pero el lector devuelve más datos, así que cambian las instantáneas de archivos leídos completos.

### Node.js 20 ya no es compatible

`engines` ahora es `^22.13.0 || >=24`. Node.js 20 llegó al final de su vida útil el 30 de abril de 2026, y la suite de pruebas ya no se ejecuta en él. Un gestor de paquetes con `engine-strict` se niega a instalar 3.0 en Node.js 20. Quédate en 2.2 hasta que puedas pasar a Node.js 22.13 o posterior.

### El escritor de streaming necesita `CompressionStream`

`createExcelWorkbookStream` ahora comprime con el `CompressionStream('deflate-raw')` del propio entorno en lugar de fflate. Lo tienen Node.js 22.13, las versiones actuales de Bun y Deno, Chrome y Edge 103, Firefox 113 y Safari 16.4 o posteriores. En un navegador más antiguo, el stream lanza un `ExcelBridgeError` con el código `UNSUPPORTED` antes de leer una fila; usa ahí `ExcelWriter`, que sigue comprimiendo con fflate.

La API y el XML dentro del archivo son los mismos. Los bytes comprimidos cambian, así que una prueba que compare archivos completos o su hash necesita una nueva referencia. Una parte o un libro de más de 4 GiB lanza `UNSUPPORTED`. Escribir 50,000 filas × 10 columnas tardó más de 50% menos en Node.js 22 y 24 y alrededor de 30% menos en Chrome 156.

### Un tamaño de parte falsificado lanza `INVALID_FILE`

Un encabezado ZIP que declara una parte mucho mayor de lo que caben en sus bytes comprimidos, como 2 GiB para unos cientos de bytes, ahora lanza un `ExcelBridgeError` con el código `INVALID_FILE`. 2.2 lanzaba `LIMIT_EXCEEDED` con `limit: 'maxPartBytes'`. La comprobación viene de fflate 0.8.4, que compara cada tamaño declarado con lo máximo que DEFLATE puede expandir los datos antes de descomprimir nada, así que ninguna de las dos versiones reserva memoria. Se aplica a todas las API que cargan el archivo completo: `ExcelReader`, `parseExcel`, `Workbook`, `fillTemplate` y `patchWorkbook`. `streamSheetRows` cuenta los bytes a medida que los descomprime y no cambia. Las instalaciones de 2.2 que resolvieron fflate 0.8.4 ya se comportan así.

Un tamaño declarado que DEFLATE sí podría alcanzar pero que supera `maxPartBytes` sigue lanzando `LIMIT_EXCEEDED`. Si tratas `LIMIT_EXCEEDED` como señal de un archivo hostil, trata `INVALID_FILE` de la misma forma.

### Valores que devuelve el lector

- **Se leen los colores de tema e indexados** como `#RRGGBB`, en fuentes, rellenos, bordes, formatos condicionales y colores de pestaña. 2.2 los omitía, así que una fuente de un archivo escrito por ExcelJS o SheetJS, que usa el color de tema 1, ahora se lee `color: '#000000'`, y un borde con un color de tema se lee con su color en lugar de negro.
- **Los formatos de número integrados se leen como su código de formato**, por ejemplo `'0.00'` para el id 2 y `'0.00%'` para el id 10. 2.2 devolvía solo los formatos personalizados y los formatos integrados de fecha y hora. La fecha corta integrada (id 14) sigue sin dar `numberFormat`. Un viaje de ida y vuelta con `Workbook` escribe estos códigos como formatos personalizados.
- **Se leen más campos de estilo**: `strike`, `textRotation`, `indent`, `shrinkToFit`, `locked`, `hidden` y los bordes diagonales.
- **Una celda de texto con texto enriquecido conserva en `value` el texto unido y añade `richText`**, la lista de tramos.
- **`ParsedWorkbook` puede tener `date1904`**, y `ParsedSheet` y `ParsedWorkbook` pueden tener `notes`, `tables`, `protection` e `images` cuando los pides con `readNotes()`, `readTables()`, `readProtection()` y `readImages()`. Cada uno aparece solo cuando el archivo lo tiene.

### Workbook

- Un viaje de ida y vuelta conserva las imágenes ancladas a celdas, las notas, las tablas de Excel, la protección de hojas y del libro, el texto enriquecido y los bordes diagonales, que 2.2 descartaba.
- `insertRows`, `deleteRows`, `insertColumns`, `deleteColumns` y `duplicateRow` mueven celdas, fórmulas y rangos como lo hace Excel. Una edición que cortaría la fila de encabezado o de totales de una tabla de Excel, o que insertaría o eliminaría columnas dentro de una tabla, lanza `INVALID_INPUT`.
- Los gráficos, las tablas dinámicas, los comentarios encadenados, las opciones de Excel 2010 de las barras de datos y los conjuntos de iconos, y las partes que la biblioteca no modela, como el tema y las macros, se siguen descartando de forma predeterminada, como en 2.2. Para conservarlos, pasa sus partes opcionales al cargar el archivo:

```ts
import { Workbook, workbookCharts, workbookUnknownParts } from 'excel-bridge';

const load = (bytes: Uint8Array): Workbook =>
  Workbook.fromBuffer(bytes, {
    charts: workbookCharts(),
    unknownParts: workbookUnknownParts(),
  });
```

  Las otras tres son `pivotTables: workbookPivotTables()`, `threadedComments: workbookThreadedComments()` y `formatExtensions: workbookFormatExtensions()`. Consulta [Partes opcionales](https://excel-bridge.kevinarias.dev/es/guide/workbook/#partes-opcionales).

### Tamaño

Tamaño del paquete, min+gzip, medido con la misma llamada a esbuild el 2026-12-21:

| Entrada | 2.2 | 3.0 |
| --- | ---: | ---: |
| `createExcelWorkbookStream` | 14.3 KB | 11.3 KB |
| `ExcelWriter` | 14.6 KB | 16.7 KB |
| `ExcelReader` | 11.9 KB | 14.4 KB |
| `streamSheetRows` | 8.9 KB | 11.3 KB |
| `Workbook` | 27.2 KB | 46.9 KB |
| `fillTemplate` | 14.2 KB | 22.0 KB |
| Todo | 43.5 KB | 152.3 KB |

fflate 0.8.4 aporta entre 0.2 y 0.4 KB a cada una de las demás entradas que comprime o descomprime.

El escritor de streaming se reduce porque ya no incluye fflate. El escritor crece por los nuevos campos de estilo, el texto enriquecido, las barras de datos, los conjuntos de iconos y el hook `transform`. El lector crece porque vuelve a leer colores, texto enriquecido, los nuevos campos de estilo y las reglas nuevas; leer notas, tablas y protección es una importación aparte. `Workbook` es el que más crece, porque un viaje de ida y vuelta incluye el lector, el escritor y los helpers de imágenes, notas, tablas y protección. Las cinco partes opcionales de `Workbook` juntas lo llevan a 77.3 KB. "Todo" crece a más del triple porque ahora incluye los lectores y escritores de `.xls`, `.xlsb` y ODS, los gráficos y las tablas dinámicas; las demás exportaciones nuevas no añaden nada si no las importas.

### Novedades

- `parseXls`, `parseXlsFromFile` y `createXlsBuffer` para archivos `.xls` de Excel 97-2003, `parseXlsb` y `createXlsbBuffer` para `.xlsb`, `parseOds` y `createOdsBuffer` para hojas de cálculo OpenDocument, y `detectSpreadsheetFormat` para distinguirlos.
- `chart()`, `pivotTable()` y `threadedComment()`, con `readCharts()`, `readPivotTables()` y `readThreadedComments()` para volver a leerlos.
- `dataBar()` e `iconSet()` para las opciones de Excel 2010, con `readFormatExtensions()`, y `tableStyle()` para estilos de tabla propios.
- Las partes opcionales de `Workbook`: `workbookCharts()`, `workbookPivotTables()`, `workbookThreadedComments()`, `workbookFormatExtensions()` y `workbookUnknownParts()`.
- Notas, tablas, imágenes y `sheetRules()` en el escritor por streaming, y `readStreamStyles()` para `streamSheetRows`.
- La entrada `excel-bridge/worker`, que lee y escribe en un Web Worker.
- La entrada `excel-bridge/sheetjs`, una API compatible con SheetJS, y el comando `excel-bridge migrate-sheetjs`.
- `formatCellValue` y `sheetToHtml`.
- `note()`, `table()`, `sheetProtection()` y `workbookProtection()`, las celdas con texto enriquecido, las barras de datos, los conjuntos de iconos y la opción `transform` del escritor.
- `readImages()`, `readNotes()`, `readTables()` y `readProtection()`, y `streamSheetRows` desde un `ReadableStream` o un `AsyncIterable`.
- `fillTemplate` con `insertRows`, y `patchWorkbook` con ediciones que duplican, insertan y eliminan filas e insertan y eliminan columnas.
- `tanStackTableToSheet`, `agGridToSheet` y `muiDataGridToSheet`.

## De 2.1 a 2.2

La versión 2.2 añade `streamSheetRows`, que lee una hoja fila por fila con una cantidad de memoria estable. No cambia ningún comportamiento existente, así que el código escrito para 2.1 no necesita cambios. Consulta [Lee un archivo grande fila por fila](https://excel-bridge.kevinarias.dev/es/guide/reading/#lee-un-archivo-grande-fila-por-fila).

## De 2.0 a 2.1

La versión 2.1 añade funciones y lee un caso más correctamente. La mayoría del código no necesita cambios. La versión de correcciones 2.0.1, publicada antes, rechaza entradas que antes producían archivos que Excel tenía que reparar, así que revisa primero su lista si actualizas directamente desde 2.0.0.

### Llamadas que ahora lanzan un error (desde 2.0.1)

Cada una de estas lanza un `ExcelBridgeError` con el código `INVALID_INPUT`, donde 2.0.0 escribía XML que Excel reparaba o rechazaba:

- Un índice de fila o de columna que no es un número entero, incluido `NaN`, en los datos de una hoja, en `Workbook.setCellValue` y en `Workbook.setCellStyle`. Una clave no numérica en el arreglo de datos, como `data['total'] = [...]`, ahora lanza `Row index NaN ...` en lugar de escribir `<row r="NaN">`.
- Un ancho de columna que es `NaN`, negativo o mayor que 255. Una entrada que falta (`undefined` o `null`) se omite, como antes los huecos.
- Un `freezePane` con un `row` o un `col` negativo o fraccionario.
- Un rango combinado que no es un rango válido, queda fuera de la hoja o se superpone con otro rango combinado.
- Una validación o un formato condicional cuyo rango no es un rango válido o una lista de rangos, un `type` de validación que el escritor no conoce, o un operador fuera de los ocho que enumera [Agrega reglas](https://excel-bridge.kevinarias.dev/es/guide/rules/).
- `dataValidation.list` con una opción que contiene una coma, o con opciones que suman más de 255 caracteres. Pon esas opciones en celdas y pasa una fórmula de rango como `formula1: '$Z$1:$Z$80'`.

### Valores que devuelve el lector

- **Las fechas con hora son exactas** (desde 2.0.1). 2.0.0 truncaba el número de serie, así que alrededor de una de cada nueve horas del día volvía un milisegundo antes, como `00:00:06.999` para `00:00:07`.
- **Las fechas anteriores al 1 de marzo de 1900 coinciden con Excel** (desde 2.0.1), en el lector y en `dateToExcelSerial` y `excelSerialToDate`. Antes estaban desfasadas un día, porque Excel cuenta un 29 de febrero de 1900 que nunca existió.
- **Los atributos de fuente desactivados se leen como desactivados** (desde 2.0.1): `<b val="0"/>`, `<i val="false"/>` y `<u val="none"/>` se leían como negrita, cursiva y subrayado.
- **Una celda numérica con texto como `12abc` se lee como el error `#NUM!`** (desde 2.0.1). 2.0.0 la leía como `12`.
- **Una regla `cellValue` puede volver como `{ formula }`** (desde 2.0.1). Una regla que compara con una celda, como `<formula>$B$1</formula>`, se lee como `value: { formula: '$B$1' }`, y un operando de texto se lee con sus comillas dobladas deshechas. `value` y `value2` tienen el tipo `ConditionalFormatValue`, así que el código TypeScript que los reducía a `string | number` necesita una rama para el objeto.
- **Un seguidor de fórmula compartida tiene su fórmula** (2.1). Se lee con la fórmula de la maestra trasladada a su propia celda, como `A2*2` bajo una maestra `A1*2`, donde 2.0 no devolvía `formula`. `Workbook` guarda cada seguidor como una fórmula normal.
- **`ParsedSheet` y `ParsedWorkbook` tienen más campos** (2.1): `rowOutlineLevels`, `columnOutlineLevels`, `view` y `pageSetup` en una hoja, y `definedNames` en el libro. Solo aparecen cuando el archivo los define, pero las instantáneas de archivos leídos completos cambian.

### Salida

- **Los retornos de carro sobreviven un viaje de ida y vuelta** (desde 2.0.1). El escritor guarda `\r` como `_x000D_`, como hace Excel, así que `'a\r\nb'` ya no vuelve como `'a\nb'`.
- **Los anchos de columna iguales y contiguos se escriben como un solo tramo `<col>`** (desde 2.0.1), y un hueco en `columnWidths` no escribe nada. Los archivos con esos anchos cambian de bytes, pero se abren igual.
- **Los rangos de combinación, validación y formato condicional se escriben en su forma canónica** (desde 2.0.1), como `a1:b2` como `A1:B2`.
- **Un viaje de ida y vuelta con `Workbook` conserva más** (2.1): niveles de esquema, la vista de la hoja, la configuración de página con área y títulos de impresión, y los nombres definidos, que 2.0 descartaba.

### Tamaño y velocidad

Tamaño del paquete, min+gzip, medido con la misma llamada de esbuild en cada versión:

| Entrada | 2.0.0 | 2.0.1 | 2.1 |
| --- | ---: | ---: | ---: |
| `createExcelWorkbookStream` | 12.4 KB | 12.7 KB | 14.3 KB |
| `ExcelWriter` | 12.9 KB | 13.4 KB | 14.6 KB |
| `ExcelReader` | 9.9 KB | 10.1 KB | 12.0 KB |
| `Workbook` | 22.0 KB | 22.6 KB | 27.3 KB |
| `ExcelBridge` | 22.1 KB | 22.7 KB | 27.4 KB |
| Todo | 25.8 KB | 26.5 KB | 40.9 KB |

El escritor crece sobre todo por los niveles de esquema y los puntos de enganche de las opciones nuevas; el lector, porque vuelve a leer vistas de hoja, configuración de página, niveles de esquema y nombres definidos, y sigue las fórmulas compartidas. `sheetView`, `pageSetup`, `definedNames` e `image` se importan por separado y suman unos 0.2, 1.0, 0.4 y 1.2 KB sobre `ExcelWriter`, y las demás exportaciones nuevas, como `fillTemplate` o `readSheetWithSchema`, no añaden nada si no las importas. El `autoWidth` del escritor de streaming guarda en memoria las primeras `autoWidthRows` filas (1,000 por defecto) antes de escribirlas.

Escribir 100,000 × 10 celdas que llevan todas un estilo con bordes tarda unos 2.1 a 2.6 s en lugar de 3.3 a 3.6 s, y unos 2.0 s en lugar de 4.2 a 4.5 s cuando la hoja también tiene un hipervínculo. Leer ese archivo tarda unos 2.0 s en lugar de 3.3 s. Se midió en una sola máquina con Node 22, antes y después del cambio.

### Novedades

- `view: sheetView({...})`, `pageSetup: pageSetup({...})`, `rowOutlineLevels` y `columnOutlineLevels` en una hoja, y `definedNames: definedNames([...])` en las opciones del escritor. Consulta [Define el diseño de las hojas](https://excel-bridge.kevinarias.dev/es/guide/layout/).
- `image()` para imágenes PNG, JPEG y GIF.
- `NUMBER_FORMATS` y `currencyFormat`.
- `autoWidth` e `images` en el escritor de streaming.
- `fillTemplate` y `patchWorkbook`, que cambian valores de celda y conservan todas las demás partes de un archivo.
- `readSheetWithSchema`, `sheetToCsv`, `csvToRows` y `tableToSheet`.
- `parseExcel`, `ExcelReader.parseFromBuffer` y `Workbook.fromBuffer` aceptan un `ArrayBuffer` (desde 2.0.1).

## De 1.x a 2.0

La versión 2.0 cambia lo que significa una cadena simple, lo que devuelven el lector y `Workbook`, y lo que exporta el paquete. La mayoría del código necesita una búsqueda y unas pocas ediciones. Haz el primer paso en 1.6, antes de actualizar.

### Antes de actualizar: escribe las fórmulas como objetos

En 1.x, una cadena que empieza con `=` se escribía como fórmula. En 2.0 es texto. El cambio falla en silencio: una celda que tenía `=SUM(A1:A3)` como fórmula ahora muestra esos caracteres como texto.

| Escribes | 1.x | 2.0 |
| --- | --- | --- |
| `'=SUM(A1:A3)'` | una fórmula | el texto `=SUM(A1:A3)` |
| `{ formula: 'SUM(A1:A3)' }` | una fórmula | una fórmula, los mismos bytes |
| `{ formula: 'x', result: 4 }` | una fórmula con un valor guardado | lo mismo |
| `{ text: '=SUM(A1:A3)' }` | texto | texto, los mismos bytes que la cadena simple |

`{ formula }` y `{ text }` ya existen en 1.6 y significan lo mismo allí, así que puedes migrar primero y actualizar después. Los archivos no cambian.

Encuentra las cadenas con esta regla de ESLint:

```js
{
  rules: {
    'no-restricted-syntax': [
      'error',
      {
        selector: 'Literal[value=/^=/]:not(Property[key.name="text"] > Literal)',
        message: "A string that starts with '=' is text in excel-bridge 2.0. Use { formula: '...' } for a formula.",
      },
      {
        selector: 'TemplateLiteral > TemplateElement.quasis:first-child[value.raw=/^=/]',
        message: "A string that starts with '=' is text in excel-bridge 2.0. Use { formula: '...' } for a formula.",
      },
    ],
  },
}
```

Si las fórmulas te llegan como cadenas desde un archivo de configuración, una base de datos o una API, conviértelas al recibirlas. Esto vuelve a activar la inyección de fórmulas para esos datos, así que hazlo solo con datos de confianza. `{ formula }` ignora un `=` inicial, así que la cadena completa, con el `=`, da los mismos bytes que 1.x.

```ts
import type { CellValue } from 'excel-bridge';

const asFormulas = (rows: CellValue[][]): CellValue[][] =>
  rows.map(row =>
    row.map(cell =>
      typeof cell === 'string' && cell.startsWith('=') ? { formula: cell } : cell
    )
  );
```

La ventaja es que exportar datos de usuarios ya no puede crear una fórmula por accidente. Un texto como `=== Summary ===` ya no necesita un envoltorio.

### Escritura

- **`CellValidation.options` desapareció**, tanto en las reglas que escribes como en `ParsedSheet.validations`. Una regla de lista usa `formula1`. `dataValidation.list(range, values)` no cambia para quien la llama. Una lista escrita a mano necesita `formula1: '"a,b"'`, y una lista sin `formula1` lanza `Validation at A2:A5 needs formula1`. Para leer los valores de una lista en línea: `rule.formula1?.match(/^"(.*)"$/s)?.[1].replace(/""/g, '"').split(',')`.
- **Se eliminan `ExcelWriter.addValidation`, `addStyle`, `createSimple` y `createSimpleBuffer`.** Define tú mismo `data[data.length - 1].validations` y `.styles`, o usa `dataValidation`, y usa `createExcelFile` o `createExcelFileBuffer` para una sola hoja.
- **`SheetLayout` está completo.** Ahora contiene `freezePane` y `columnWidths`, además de `rowHeights`, `hiddenRows` y `hiddenColumns`. `calculateColumnWidths` recibe `CellValue[][]`.

### Lectura

- **`ParsedCell` es una unión por `type`.** `cell.value` ya no es `any`. Acota con `cell.type` y `value` tiene el tipo correcto. Una celda `'error'` tiene `ExcelErrorValue | string`. Una celda de fórmula tiene el tipo y el valor de su resultado guardado, y `formula` no existe o no está vacía.
- **`ParsedSheet.data` se indexa por la posición de la fila.** `data[4]` es la fila 5. Una fila que no está en el archivo es un hueco, `data.length` es la última fila más uno, y un elemento `<row>` vacío también es un hueco, así que un ciclo de ida y vuelta ya no agrega filas. Usa `forEach`, `Object.values` o `flat()`. Un `for...of` produce `undefined` en un hueco, usar spread en el arreglo convierte cada hueco en `undefined`, y `JSON.stringify` escribe `null` por cada uno: un archivo cuya única fila está en el índice 1,000,000 produce más de 5 millones de caracteres (5,000,090 con una celda numérica).
- **Las filas y las celdas sin atributo `r`** reciben la posición siguiente a la anterior, así que `rowIndex` nunca es `NaN`. Las filas duplicadas se fusionan, y gana la celda que aparece después.
- **Una validación de lista sin origen ya no se devuelve.** Un `<dataValidation type="list">` sin `<formula1>` se leía como `{ type: 'list', options: '' }`.
- **`cell.coordinate` sale de la posición de la celda.** Se construye con la fila y la columna, no se copia del atributo `r` de la celda, así que una celda con `r="B7"` dentro de la primera fila se lee como `B1`.
- **Un seguidor de fórmula compartida no tiene `formula`.** Se lee como su valor guardado, que `Workbook` guarda como un valor simple.
- **Se corrigen cuatro lecturas erróneas.** Un libro en el sistema de fechas 1904 devuelve las fechas correctas. Una celda `t="d"` ISO 8601 devuelve una `Date` (se ignora una `Z` final). Un texto que no es `YYYY-MM-DD` ni `YYYY-MM-DDTHH:MM[:SS[.fff]]`, como una fecha con desfase o con un espacio en lugar de `T`, se lee como cadena, que es lo que muestra Excel. Los escapes como `_x000D_` se decodifican en el texto. Solo un panel `frozen` o `frozenSplit` pasa a ser `freezePane`; un panel dividido ya no se lee como un panel inmovilizado de esa cantidad de filas.
- **El texto que parece un escape se escribe de forma segura.** El escritor escribe el guion bajo de un texto como `_x000D_` como `_x005F_`, así que el texto que escribes es el texto que lees. El resto del texto se escribe como antes.
- **`CellStyle` reemplaza a `ParsedCellStyle`.** Un estilo leído de un archivo se puede volver a escribir tal cual. `CellStyle` acepta un argumento de tipo opcional para el borde, con un valor predeterminado, así que los usos existentes siguen funcionando.

### Workbook

- **`getCellValue` y `getSheetData` devuelven lo que cargan.** Una fórmula cargada es `{ formula, result? }` y un error cargado es `{ error }`. El texto sigue siendo texto, incluido el que empieza con `=`. El código que comparaba un valor con `'#N/A'` o imprimía `String(value)` para una celda de fórmula ahora ve un objeto. `typeof value === 'object' && value !== null && 'formula' in value` acota a una fórmula, y `'error' in value` a un error.
- **Se conservan los resultados guardados de las fórmulas.** 1.6 los descartaba al guardar. Un resultado no cambia cuando editas las celdas de las que depende, así que puede quedar desactualizado hasta que Excel recalcule al abrir. Para descartar uno, asigna a la celda `{ formula: cell.formula }`.
- **`splice` y `unshift` en las filas de `getSheetData` son seguros.** Ya no se rastrea nada por posición.

### Errores y límites

- **Todo lo que la biblioteca lanza a propósito es un `ExcelBridgeError`** con un `code` (`INVALID_INPUT`, `INVALID_FILE`, `LIMIT_EXCEEDED` o `UNSUPPORTED`). Los mensajes no cambian, salvo el del límite de celdas que aparece más abajo. `error.name` ahora es `ExcelBridgeError`, así que el código que lo comparaba con `'Error'` debe usar `isExcelBridgeError(error)` o `error instanceof Error`. Un error de `parseFromBuffer` conserva el prefijo `Failed to parse Excel file:` y deja el error original en `cause`.
- **`new ExcelReader()` tiene límites.** Rechaza los archivos que superan `maxCells: 5_000_000` (ahora cuenta todas las celdas, no solo el relleno), `maxPartBytes: 268_435_456`, `maxTotalBytes: 536_870_912` y `maxSheets: 1_000`, con `LIMIT_EXCEEDED`. Una parte que declara un tamaño mayor que su límite se rechaza antes de descomprimirla. Pasa `Infinity` en cada uno para quitar los topes. El mensaje `Workbook pads more than 5000000 empty cells to keep rows rectangular` ahora es `Workbook has at least N cells, counting the empty cells that pad rows, over the limit maxCells of 5000000`.
- **El lector de XML es más estricto.** Una etiqueta que no coincide o que no se cierra, un atributo sin comillas y un documento que termina antes de tiempo ahora lanzan `INVALID_FILE`, donde 1.x leía lo que podía. Una parte con `DOCTYPE` o en UTF-16 se rechaza. Una parte `docProps` mal formada se omite, así que sus metadatos quedan vacíos. Una referencia numérica de carácter como `&#233;` se decodifica.
- **Los archivos con espacios de nombres XML con prefijo se leen correctamente.** Una hoja escrita como `<x:worksheet>` ya no se lee como vacía.
- **Las celdas `t="str"` con `xml:space="preserve"`**, como las escribe SheetJS, se leen como su texto en lugar de `[object Object]`.

### Exportaciones eliminadas

| Eliminado | Usa en su lugar |
| --- | --- |
| `StyleManager` | Nada: solo servía a los generadores de XML. |
| `generateSheetXml`, `generateSharedStringsXml`, `generateStylesXml`, `generateContentTypesXml`, `generateWorkbookXml`, `generateWorkbookRelsXml`, `generateRootRelsXml`, `generateCorePropsXml`, `generateAppPropsXml`, `generateSheetRelsXml`, `generateColsXml` | `ExcelWriter` o `createExcelWorkbookStream` para archivos completos. Las partes no se pueden usar por separado. |
| `createExcelBlob`, `createExcelBuffer`, `extractExcelFiles`, `validateExcelStructure` | `fflate` directamente (`zipSync`, `unzipSync`, `strToU8`, `strFromU8`). Agrégalo a tus propias dependencias: excel-bridge no lo instala desde 3.1. |
| `XML_NS`, `CONTENT_TYPES`, `RELATIONSHIP_TYPES`, `CELL_TYPES` | Nada: la biblioteca los fija en su código. |
| `isDateNumFmtId`, `isDateFormatCode`, `validateRowIndex`, `validateColIndex`, `validateCellValue` | Nada: son detalles internos del lector y del escritor. |
| Tipos `ParsedCellStyle`, `Font`, `Fill`, `Border`, `ExcelStyle`, `CellAlignment`, `ExcelFiles`, `SheetGenerationOptions`, `DefinedName` | `CellStyle` para los estilos. Los demás no tienen reemplazo. |

`parseExcel`, `createExcelFile`, `createExcelFileBuffer` y `ExcelBridge` se mantienen. `isExcelErrorValue` es nuevo.

### Novedades

- `sheetToObjects`, `objectsToSheet` y `objectsToStreamingSheet`: filas como objetos con tipo.
- `downloadXlsx`, `toReadableStream`, `xlsxResponse` y `XLSX_CONTENT_TYPE`: enviar un archivo a un navegador o desde un servidor.
- `ExcelBridgeError`, `isExcelBridgeError` y `isExcelErrorValue`.
- Opciones del lector en `ExcelReader`, `parseExcel`, `ExcelBridge.read`, `ExcelBridge.readFromFile`, `Workbook.fromBuffer` y `Workbook.fromFile`.

### Tamaño y velocidad

Tamaño del paquete, min+gzip, medido con la misma llamada de esbuild en ambas versiones:

| Entrada | 1.6.0 | 2.0 |
| --- | ---: | ---: |
| `createExcelWorkbookStream` | 12.3 KB | 12.4 KB |
| `ExcelWriter` | 12.9 KB | 12.9 KB |
| `ExcelReader` | 28.8 KB | 9.9 KB |
| `Workbook` | 41.0 KB | 22.0 KB |
| `ExcelBridge` | 41.2 KB | 22.1 KB |
| Todo | 43.7 KB | 25.8 KB |

Leer un archivo de 50,000 × 10 tarda unos 0.27 s en lugar de 1.5 s, y el pico de memoria del proceso del benchmark baja de 859 a 451 MiB (Node 24.19, Apple M4). El lector es más rápido porque analiza el XML con su propio tokenizador, y el paquete ahora depende solo de `fflate`. La escritura es tan rápida como antes.

## De 1.5 a 1.6

Todo lo que podías escribir en 1.5 sigue escribiendo el mismo archivo, salvo por las notas de salida que aparecen más abajo. Las funciones nuevas son aditivas. Cuatro tipos de cambio pueden afectar al código: tipos de TypeScript que se amplían, unas pocas llamadas que ahora lanzan un error, valores de salida y del lector que difieren, y ciclos de ida y vuelta de `Workbook` que conservan más.

### Tipos que se amplían (solo TypeScript)

Los valores en tiempo de ejecución de estos no cambian, salvo `ParsedSheet.styles[...].border` (consulta "Valores que devuelve el lector"), pero el código que acota los tipos anteriores puede dejar de compilar.

- **`CellValue`** ahora también cubre `FormulaCell`, `TextCell` y `ErrorCell`. El código que lee valores (`getCellValue`, `getSheetData`) y comprueba `typeof value === 'object'` para encontrar un `Date` necesita `value instanceof Date`. Asignar `getSheetData()` a un arreglo de la unión anterior (`string | number | boolean | Date | null | undefined`) requiere `CellValue`.
- **Los literales de arreglo de objetos de celda**, como `[[{ error: '#N/A' }]]`, infieren `string` para el error. Anota el arreglo como `CellValue[][]`, o escribe `{ error: '#N/A' as const }`.
- **`CellStyle.border`** es `CellBorder`: `boolean`, un estilo de línea, `{ style, color? }` o entradas por lado. `ParsedSheet.styles[...].border` es `true` para el recuadro delgado simple y, en cualquier otro caso, un objeto con una entrada por lado, así que `const border: boolean | undefined = style.border` ya no compila. Las comprobaciones de valor verdadero siguen funcionando.
- **`ParsedSheet`, `SheetOptions` y `StreamingSheetInput`** incorporan `rowHeights`, `hiddenRows` y `hiddenColumns`. Una comprobación exhaustiva sobre sus claves necesita las nuevas.
- **`generateColsXml(widths, layout?)`** recibe un objeto de diseño como segundo argumento e ignora un número, así que pasarla directamente a `Array.prototype.map` sigue ejecutándose pero ya no pasa la comprobación de tipos. Una subclase de `StyleManager` que declara sus propios miembros privados `registerStyle`, `styleIds` o `internXf` entra en conflicto con los nuevos miembros privados.

### Llamadas que ahora lanzan un error

| Entrada | Qué hacer |
| --- | --- |
| `{ formula: '' }` (o `{ formula: '=' }`) | Pasa una fórmula. La abreviatura de cadena `'='` no cambia. |
| `{ error: '#SPILL!' }` o cualquier error fuera de los siete clásicos | Usa `#NULL!`, `#DIV/0!`, `#VALUE!`, `#REF!`, `#NAME?`, `#NUM!` o `#N/A`, o escribe el texto con `{ text }`. |
| Una altura de fila de 0 o mayor que 409.5, o un índice de fila o columna oculta que no es un número entero (filas de 0 a 1,048,575, columnas de 0 a 16,383) | Corrige el valor. |
| Un estilo de línea de borde distinto de los 13 nombres, un color que no es hexadecimal, o un valor verdadero que no es un borde (`1`, `'true'`, `{ left: true }`) | Usa `true`, un estilo de línea, `{ style, color? }` o entradas por lado. |
| Un objeto de borde que mezcla `color` con claves de lado (`{ left: 'thin', color: '#000000' }`) | Pon el color dentro de cada lado. TypeScript también rechaza `{ left: 'thin', style: 'thin' }`; en tiempo de ejecución se ignoran sus claves de lado. |

Un objeto con claves `formula`, `text` o `error` se escribía como el texto `[object Object]`, y `{ formula: 1 }` o `{ text: 1 }` ahora lanzan `Cell A1 needs a string formula or text`. `{}` y `[]` como `border` (sin tipo, solo JavaScript) dibujaban un recuadro y ahora significan que no hay borde.

### Salida

- **Los estilos iguales comparten una entrada.** Los estilos redundantes (indicadores `false` explícitos, `#f00` junto a `#FF0000`, `fontName: 'Calibri'` escrito de forma explícita, estilos de formato condicional iguales) ahora se reducen a uno, así que los conteos de `styles.xml` y los índices `s=` pueden cambiar. `ExcelReader` devuelve los mismos valores y estilos. `border: false` (o `null`, `0`, `''`) ya no agrega un segundo borde vacío.
- **`generateStylesXml()` sin argumento** devuelve lo mismo que `generateStylesXml(new StyleManager())`, que es el `styles.xml` de un archivo de `ExcelWriter` sin estilos.
- **Se escribe el estilo de una celda `Date`.** La negrita, el relleno, el borde, la alineación y un `numberFormat` de fecha se ignoraban. Un `numberFormat` que no es un formato de fecha se sigue ignorando en una celda `Date`, y un hipervínculo sobre una celda `Date` ahora le da la fuente de hipervínculo.
- **Una columna oculta sin ancho** se escribe con ancho `9.140625`, el ancho de columna predeterminado en los archivos de Excel.
- **Tamaño:** `ExcelWriter` pasa de 12.5 a 12.9 KB min+gzip, el escritor de streaming de 11.9 a 12.3 KB, `ExcelReader` de 28.2 a 28.7 KB y `Workbook` de 39.9 a 41.0 KB.

### Valores que devuelve el lector

- **Las celdas con un formato de número de fecha informan su estilo** cuando además tiene un formato de número personalizado, fuente, relleno, borde o alineación, sea cual sea el tipo de celda (una cadena o una celda vacía pueden llevar uno), y `numberFormat` lleva el código de los ids integrados del 15 al 22 y del 45 al 47. Una celda de fecha corta simple sigue sin informar ninguno, y `Workbook.getCellStyle` cambia de la misma manera.
- **`border` en un estilo leído** era `true` para cualquier borde. Ahora es `true` solo para una línea negra delgada en los cuatro lados y, en cualquier otro caso, un objeto con una entrada `{ style, color? }` por cada lado que tiene una línea, por ejemplo `{ left: { style: 'thin' } }`. Reemplaza `style.border === true` por una comprobación de valor verdadero.
- **Un valor numérico vacío** (`<v></v>`) se lee como una celda vacía en lugar de `#NUM!`. Un `<col>` sin ancho ya no se lee como `NaN`, y un borde con `style="none"` ya no se lee como un borde.
- **`rowHeights`, `hiddenRows` y `hiddenColumns`** aparecen en `ParsedSheet` solo en los archivos que los tienen.

### Workbook

- **Un ciclo de ida y vuelta ahora conserva** los bordes por lado, las alturas de fila, las filas ocultas y las columnas ocultas, los estilos de celda de fecha y los formatos de fecha personalizados, las siete celdas de error clásicas y el texto que empieza con `=`. Un archivo que dependía de que al guardar se mostraran las filas o columnas ocultas ahora las mantiene ocultas.
- **Los errores cargados y el texto con `=` conservan su tipo al guardar.** `getCellValue` y `getSheetData` siguen devolviendo las mismas cadenas (`'#N/A'`, `'=== Summary ==='`), así que el código que solo lee valores no se ve afectado. Volver a escribir esas cadenas con `setCellValue` o `addSheet` guarda `'=== Summary ==='` como fórmula y `'#N/A'` como texto, así que envuélvelas en `{ text }` y `{ error }`. Antes, un `=== Summary ===` cargado se guardaba como fórmula.
- **`removeAutoFilter` muestra las filas bajo el rango eliminado.** Las filas ocultas por un filtro siguen ocultas cuando cargas y guardas, porque los criterios no se conservan.
- **Los resultados de fórmula en caché no se conservan.** Las fórmulas siguen cargándose como cadenas `'=…'` y se guardan sin resultado.
- **Novedad:** `setRowHeight`, `getRowHeight`, `setRowHidden`, `isRowHidden`, `setColumnHidden` y `isColumnHidden`.

### Novedades y recomendaciones

Celdas `{ formula, result? }`, `{ text }` y `{ error }`; bordes por lado con 13 estilos de línea y colores RGB; estilos en celdas `Date`; `rowHeights`, `hiddenRows` y `hiddenColumns` en `ExcelWriter`, el escritor de streaming y `Workbook`. Prefiere `{ formula }` y `{ text }` en el código nuevo: la abreviatura de cadena `'='` sigue siendo una fórmula durante todo 1.x, y `{ text }` es la forma de guardar texto que empieza con `=`. Los tipos exportados `Font`, `Fill`, `Border`, `ExcelStyle` y `CellAlignment` ya no los usa la biblioteca y se eliminarán en 2.0.

## De 1.4 a 1.5

### Llamadas que ahora lanzan un error

Los escritores producían un archivo con estas entradas. Un archivo que Excel repara, o que otros lectores rechazan, es peor que un error en la llamada.

| Entrada | Qué hacer |
| --- | --- |
| Un nombre de hoja de más de 31 caracteres, con `\ / ? * [ ] :`, un carácter de control o un apóstrofo en cualquiera de los extremos, el nombre `History` (Excel lo reserva), o dos nombres iguales sin distinguir mayúsculas de minúsculas | Acórtalo o cámbiale el nombre. |
| Un libro sin hojas, o con todas las hojas ocultas | Agrega una hoja, o deja una visible. |
| Un color que no es `#RGB`, `#RRGGBB` ni `#AARRGGBB` (`red`, `rgb(…)`) | Conviértelo a hexadecimal. |
| `NaN`, `Infinity` o un `Date` no válido en una celda | Reemplázalo antes de escribir, por ejemplo `Number.isFinite(value) ? value : null`. El error nombra la celda. |

Esto se aplica a `ExcelWriter`, `createExcelWorkbookStream`, `Workbook.toBuffer`/`toBlob` y a `Workbook.addSheet`, que ahora también compara los nombres sin distinguir mayúsculas de minúsculas.

Un libro cargado con `Workbook.fromBuffer` conserva los nombres que tenía. Si alguno tiene más de 31 caracteres, la carga funciona y guardar lanza un error; llama primero a `workbook.renameSheet(from, to)`. Las fórmulas que mencionan el nombre anterior no se reescriben.

El lector lanza un error para una celda o fila fuera de la cuadrícula de Excel (más allá de la columna `XFD` o de la fila 1,048,576) y para un libro que necesita más de 5,000,000 celdas vacías de relleno para mantener rectangulares las filas. Ambos casos corrían el riesgo de agotar la memoria.

### Valores que devuelve el lector

- **Las celdas de error** (`#DIV/0!`) se leían como el número `NaN`. Ahora se leen como `type: 'error'` con el texto como valor, así que un `switch` sobre `ParsedCell['type']` necesita un caso para `'error'`. Un número que no es finito (`1e999`) se lee como el error `#NUM!`.
- **Sin conversión numérica.** Los valores de atributos y de texto se devuelven tal como están escritos. Un formato de número `0.00` se leía como `0`, y un nombre de hoja o un título `007` como `7`. Si dependías de un número ahí, conviértelo tú mismo.
- **`ParsedSheet.validations`** contiene reglas completas (`type`, `operator`, `formula1`, `formula2`, `allowBlank`) en lugar de `{ range, options }`. `options` sigue conteniendo los valores de una lista en línea. Para los demás tipos ahora es la primera fórmula con sus comillas intactas (antes se quitaban), y las reglas de tipo `none` ya no se devuelven.
- **`ParsedSheet.state`** es `'hidden'` o `'veryHidden'` para las hojas ocultas y no existe en los demás casos.
- **`DataValidationType`** incorpora `'time'` y `'custom'`; un `switch` exhaustivo necesita ambos.

`ParsedSheet.data` no cambia: las filas presentes en el archivo, en orden. Usa `cell.rowIndex` para la posición.

### Workbook

- **Las filas se quedan donde estaban.** Cargar un archivo con filas en blanco y guardarlo movía hacia arriba todas las filas posteriores mientras los estilos y las celdas combinadas se quedaban en su sitio. Ahora las filas conservan su posición.
- **`getSheetData(name)` puede tener huecos.** Para un archivo con filas en blanco es disperso: `length` es la última fila más uno, `for...of` produce `undefined` para una fila que falta y `JSON.stringify` escribe `null`. Usa bucles por índice con `?.`, o `forEach`, que omite los huecos. `getCellValue(sheet, row, col)` ahora coincide con la fila del archivo.
- **Las validaciones, los formatos de número y las hojas ocultas sobreviven al guardar.** Los mensajes de validación y el estilo de error no; consulta la nota sobre el ciclo de ida y vuelta en el README.
- **Novedad:** `renameSheet`, `getSheetState`, `setSheetState`.

### Empaquetado

- El mapa `exports` da `index.d.mts` a quienes importan con ESM e `index.d.ts` a quienes importan con CommonJS, exporta `./package.json`, y el paquete declara `"sideEffects": false` y `"type": "commonjs"`.
- Las exportaciones de bajo nivel (`generate*Xml`, los ayudantes de zip) ya no se describen como estables.

### Salida y tamaño

- El escritor de streaming comprime con deflate cada entrada del zip, así que SheetJS 0.18.5 y el `ZipInputStream` de Java pueden leer su salida.
- `ExcelWriter` crece de 12.0 a 12.5 KB min+gzip y `ExcelReader` de 27.6 a 28.2 KB.
