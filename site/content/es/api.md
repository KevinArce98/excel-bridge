---
title: Referencia de la API
description: Todas las exportaciones de excel-bridge con su firma, agrupadas según para qué las usas.
group: Referencia
groupOrder: 3
order: 1
---

# Referencia de la API

Todo viene de la raíz del paquete: `import { ExcelWriter } from 'excel-bridge'`. Importa la clase o función que necesites y tu empaquetador incluye solo esa parte. La capa de compatibilidad con SheetJS es una entrada aparte, `excel-bridge/sheetjs`: consulta [Compatibilidad con SheetJS](#compatibilidad-con-sheetjs). También lo es `excel-bridge/worker`, que lee y escribe en un Web Worker: consulta [Web Worker](#web-worker).

## Escribir

| Export | Firma | Notas |
| --- | --- | --- |
| `ExcelWriter` | `new ExcelWriter(options?)` | `createWorkbook(sheets): Blob` para el navegador, `createWorkbookBuffer(sheets): Uint8Array` para Node.js. |
| `createExcelFile` | `(data, options?) => Blob` | Una hoja a partir de un arreglo 2D. |
| `createExcelFileBuffer` | `(data, options?) => Uint8Array` | Lo mismo, como bytes. |
| `createExcelWorkbookStream` | `(sheets, options?) => AsyncGenerator<Uint8Array>` | Fragmentos de un `.xlsx` para exportaciones grandes. Consulta [Exporta archivos grandes con streaming](../guide/streaming/). |
| `streamToBuffer` | `(stream) => Promise<Uint8Array>` | Reúne un stream en un solo buffer. |
| `dataValidation` | `list`, `wholeNumber`, `decimal`, `textLength`, `dateBetween` | Constructores que devuelven un `CellValidation`. |
| `hyperlink` | `url`, `email`, `internal` | Constructores que devuelven un hipervínculo. |
| `image` | `(bytes, range, options?) => SheetImage` | Un PNG, JPEG o GIF para las `images` de una hoja. Consulta [Añade imágenes](../guide/images/). |
| `chart` | `(range, options: ChartOptions) => SheetChart` | Un gráfico de columnas, barras, líneas, áreas, circular, de anillo o de dispersión para los `charts` de una hoja. Consulta [Añade gráficos](../guide/charts/). |
| `sheetView` | `(view) => SheetViewPart` | Valida un `SheetView` para `options.view`. Consulta [Define el diseño de las hojas](../guide/layout/#vista-de-la-hoja). |
| `pageSetup` | `(setup) => PageSetupPart` | Valida un `PageSetup` para `options.pageSetup`. Consulta [Impresión](../guide/layout/#impresion). |
| `definedNames` | `(names) => DefinedNamesPart` | Valida los nombres para la opción `definedNames` del escritor. Consulta [Nombres definidos](../guide/layout/#nombres-definidos). |
| `note` | `(cell, text, options?: NoteOptions) => SheetNote` | Una nota para las `notes` de una hoja. `NoteOptions` es `{ author?, width?, height?, visible? }`. Consulta [Notas, tablas y protección](../guide/notes-tables/). |
| `table` | `(range, options: TableOptions) => SheetTable` | Una tabla de Excel para las `tables` de una hoja. `TableOptions` es `{ name, style?, showRowStripes?, showColumnStripes?, showFirstColumn?, showLastColumn?, totalsRow?, calculatedColumns? }`. `range` puede omitir la fila final, como en `A1:D`: consulta [Agrega tablas de Excel](../guide/notes-tables/#agrega-tablas-de-excel). |
| `sheetRules` | `(rules: SheetRules) => SheetRulesPart` | Validaciones y formatos condicionales para las `rules` de una hoja de streaming. `SheetRules` es `{ validations?, conditionalFormats? }`. Consulta [Notas, tablas y reglas en un stream](../guide/streaming/#notas-tablas-y-reglas-en-un-stream). |
| `tableStyle` | `(name, elements: TableStyleElements) => TableStylePart` | Un estilo de tabla propio, para la opción `tableStyles` del escritor. Consulta [Estilos de tabla propios](../guide/notes-tables/#estilos-de-tabla-propios). |
| `dataBar` | `(range, options?: DataBarOptions) => DataBarConditionalFormat` | Una barra de datos con las opciones de Excel 2010, para los `conditionalFormats` de una hoja. Consulta [Barras de datos y conjuntos de iconos de Excel 2010](../guide/rules/#barras-de-datos-y-conjuntos-de-iconos-de-excel-2010). |
| `iconSet` | `(range, options: IconSetOptions) => IconSetConditionalFormat` | Un conjunto de iconos con los conjuntos de Excel 2010 e iconos elegidos. |
| `sheetProtection` | `(protection?: SheetProtection) => SheetProtectionPart` | Protege una hoja, para `options.protection`. Consulta [Protege una hoja](../guide/notes-tables/#protege-una-hoja). |
| `workbookProtection` | `(protection?: WorkbookProtection) => WorkbookProtectionPart` | Protege la estructura del libro, para la opción `protection` del escritor. |
| `pivotTable` | `(options: PivotTableOptions) => SheetPivotTable` | Una tabla dinámica para la lista `pivotTables` de una hoja. Consulta [Tablas dinámicas y comentarios encadenados](../guide/pivots-comments/). |
| `threadedComment` | `(cell, options: ThreadedCommentOptions) => SheetThreadedComment` | Un hilo de comentarios de Excel 365 para la lista `threadedComments` de una hoja. Consulta [Agrega comentarios encadenados](../guide/pivots-comments/#agrega-comentarios-encadenados). |
| `createXlsbBuffer` | `(sheets: ExcelData[], options?: XlsbWriterOptions) => Uint8Array` | Un libro binario de Excel (`.xlsb`) a partir de las mismas hojas que acepta `ExcelWriter`. Las fórmulas se escriben como su `result`. Consulta [Escribe un archivo .xlsb](../guide/import-export/#escribe-un-archivo-xlsb). |
| `createXlsb` | `(sheets, options?) => Blob` | Lo mismo, como un `Blob` con el tipo MIME de `.xlsb`. |
| `createXlsBuffer` | `(sheets, options?: XlsWriterOptions) => Uint8Array` | Un `.xls` de Excel 97-2003 (BIFF8) a partir de las mismas hojas `ExcelData`. `XlsWriterOptions` es `{ definedNames? }`. Consulta [Escribe un archivo .xls antiguo](../guide/import-export/#escribe-un-archivo-xls-antiguo). |
| `createXls` | `(sheets, options?: XlsWriterOptions) => Blob` | Lo mismo, como un `Blob` de tipo `XLS_CONTENT_TYPE`. |

`ExcelWriterOptions` es `{ creator?, title?, subject?, sharedStrings?, definedNames?, protection?, tableStyles?, transform? }`, donde `tableStyles` es un `TableStylePart[]`, y `XlsbWriterOptions` es `{ creator?, title?, subject? }`. `transform` es `(parts: PackageParts) => void`, donde `PackageParts` es un `Map<string, string | Uint8Array>` con todas las partes antes de comprimirlas. Cada hoja es un `ExcelData`: `data` más, de forma opcional, `styles`, `validations`, `mergeCells`, `conditionalFormats`, `hyperlinks`, `images`, `charts`, `notes`, `tables`, `threadedComments`, `pivotTables` y `options`.

`ChartOptions` es `{ type, series?, data?, seriesBy?, title?, legend?, stacked?, xAxis?, yAxis?, secondaryYAxis?, dataLabels?, colors?, gapWidth?, holeSize?, markers?, lines?, smooth?, width?, height?, name?, description? }`. `ChartType` es `'column' | 'bar' | 'line' | 'area' | 'pie' | 'doughnut' | 'scatter'` y `ChartLegendPosition` es `'top' | 'bottom' | 'left' | 'right' | 'topRight'`. Un `ChartSeries` es `{ values, categories?, name?, color?, type?, secondaryAxis? }`, donde `name` es un texto o un `ChartSeriesName`, `{ formula, result? }`. Un `ChartAxis` es `{ title?, numberFormat?, gridlines?, min?, max? }`, y `ChartDataLabels` es `{ value?, percent?, category?, seriesName? }`. Un `ChartDefinition` es la parte de gráfico de `ChartOptions`, con `series` obligatorio y sin `data`, `seriesBy` ni la colocación.

`SheetProtection` es `{ password?, passwordHash?, selectLockedCells?, selectUnlockedCells?, formatCells?, formatColumns?, formatRows?, insertColumns?, insertRows?, insertHyperlinks?, deleteColumns?, deleteRows?, sort?, autoFilter?, pivotTables?, objects?, scenarios? }`, y `WorkbookProtection` es `{ password?, passwordHash?, lockStructure?, lockWindows? }`. `passwordHash` son cuatro dígitos hexadecimales o un `PasswordHash`, `{ algorithmName, hashValue, saltValue, spinCount }`. Una `Note` es `{ cell, text, author?, width?, height?, visible? }`, y una `TableDefinition` es `TableOptions` más `range`. `TableStyle` es `` `TableStyleLight${number}` ``, `` `TableStyleMedium${number}` `` o `` `TableStyleDark${number}` ``, y el `style` de una tabla también acepta `'none'` o el nombre de un `tableStyle()`. Una entrada de la fila de totales es un `TotalsRowValue`: una `TotalsRowFunction` (`'sum' | 'average' | 'count' | 'countNums' | 'max' | 'min' | 'stdDev' | 'var'`), `{ label }` o `{ formula }`. `TableStyleElements` asigna a cada `TableStyleElementName` un `TableStyleElement`, `{ background?, color?, bold?, italic?, underline?, strike?, border? }`, y una `TableStyleDefinition` es `{ name, elements }`.

`PivotTableOptions` es `{ name, source, target, rows, columns?, values, filters?, style?, showGrandTotals? }`, y cada `PivotValueField` es `{ field, summarize?, name?, numberFormat? }`. `PivotSummarize` es `'sum' | 'count' | 'average' | 'max' | 'min' | 'product' | 'countNums' | 'stdDev' | 'stdDevp' | 'var' | 'varp'`, y `PivotTableStyle` es `` `PivotStyleLight${number}` ``, `` `PivotStyleMedium${number}` `` o `` `PivotStyleDark${number}` ``. Una `PivotTableDefinition` es `PivotTableOptions` con `columns` y `filters` siempre presentes y con el `summarize` y el `name` de cada valor completos. `ThreadedCommentOptions` es `{ author, text, date?, replies?, resolved? }`, cada `ThreadedCommentReply` es `{ author, text, date? }`, y un `ThreadedComment` es `ThreadedCommentOptions` más `cell`.

## Leer

| Export | Firma | Notas |
| --- | --- | --- |
| `ExcelReader` | `new ExcelReader(options?)` | `parseFromBuffer(bytes): ParsedWorkbook`, `parseFromFile(file): Promise<ParsedWorkbook>`. |
| `parseExcel` | `(bytes, options?) => ParsedWorkbook` | Lo mismo que `parseFromBuffer`, como función. `bytes` es un `Uint8Array` o un `ArrayBuffer`. |
| `streamSheetRows` | `(input, options?) => AsyncGenerator<StreamedRow>` | Una hoja, fila por fila, para archivos grandes. `input` es un `Uint8Array`, un `ArrayBuffer`, un `Blob`, un `ReadableStream<Uint8Array>` o un `AsyncIterable<Uint8Array>`, como un stream de archivo de Node.js. Consulta [Lee un archivo grande fila por fila](../guide/reading/#lee-un-archivo-grande-fila-por-fila). |
| `readImages` | `() => ReadImagesPart` | Pásalo como `images` a `ExcelReader` o a `parseExcel` para leer las imágenes de cada hoja. Consulta [Lee imágenes](../guide/images/#lee-imagenes). |
| `readCharts` | `() => ReadChartsPart` | Pásalo como `charts` para leer los gráficos de cada hoja. Consulta [Lee gráficos](../guide/charts/#lee-graficos). |
| `readNotes` | `() => ReadNotesPart` | Pásalo como `notes` para leer las notas de cada hoja. Consulta [Lee notas, tablas y protección](../guide/notes-tables/#lee-notas-tablas-y-proteccion). |
| `readTables` | `() => ReadTablesPart` | Pásalo como `tables` para leer las tablas de Excel de cada hoja y los estilos de tabla del libro. |
| `readFormatExtensions` | `() => ReadFormatExtensionsPart` | Pásalo como `formatExtensions` para leer las opciones de Excel 2010 de las barras de datos y los conjuntos de iconos. Consulta [Barras de datos y conjuntos de iconos de Excel 2010](../guide/rules/#barras-de-datos-y-conjuntos-de-iconos-de-excel-2010). |
| `readProtection` | `() => ReadProtectionPart` | Pásalo como `protection` para leer la protección de hojas y del libro. |
| `readPivotTables` | `() => ReadPivotTablesPart` | Pásalo como `pivotTables` para leer las tablas dinámicas de cada hoja como `ParsedPivotTable`: una `PivotTableDefinition` más `range`. Consulta [Lee tablas dinámicas y comentarios encadenados](../guide/pivots-comments/#lee-tablas-dinamicas-y-comentarios-encadenados). |
| `readThreadedComments` | `() => ReadThreadedCommentsPart` | Pásalo como `threadedComments` para leer los hilos de comentarios de cada hoja. |
| `readStreamStyles` | `() => ReadStreamStylesPart` | Pásalo como `styles` a `streamSheetRows` para dar a cada celda su `style`. Consulta [Estilos y diseño de las filas](../guide/reading/#estilos-y-diseno-de-las-filas). |
| `parseXls` | `(bytes, options?) => ParsedWorkbook` | Un `.xls` de Excel 97-2003 (BIFF8) en el mismo `ParsedWorkbook`, con el texto de las fórmulas. `options` son las `ExcelReaderOptions`. Consulta [Lee un archivo .xls antiguo](../guide/reading/#lee-un-archivo-xls-antiguo). |
| `parseXlsFromFile` | `(file, options?) => Promise<ParsedWorkbook>` | Lo mismo, desde un `File` o cualquier `Blob`. |
| `parseXlsb` | `(bytes, options?) => ParsedWorkbook` | Un libro binario de Excel (`.xlsb`) en el mismo `ParsedWorkbook`. `options` son las `ExcelReaderOptions`, de las que solo se aplican los límites. Consulta [Lee un archivo .xlsb](../guide/reading/#lee-un-archivo-xlsb). |
| `parseXlsbFromFile` | `(file, options?) => Promise<ParsedWorkbook>` | Lo mismo, desde un `File` o cualquier `Blob`. |
| `detectSpreadsheetFormat` | `(bytes) => SpreadsheetFormat` | `'ods'` para un ZIP cuya primera entrada es el `mimetype` de una hoja de cálculo OpenDocument, `'xlsb'` para un ZIP cuyo `[Content_Types].xml` declara una parte de libro binario, `'xlsx'` para cualquier otro ZIP, `'xls'` para la firma de un archivo compuesto y `'unknown'` en los demás casos. |
| `sheetToObjects` | `(sheet, options?) => Row[]` | Una hoja como objetos con tipo. Consulta [Filas como objetos](../guide/objects/). |
| `isExcelErrorValue` | `(value) => value is ExcelErrorValue` | Verdadero para los siete valores de error clásicos. |

`ExcelReaderOptions` es `{ maxCells?, maxPartBytes?, maxTotalBytes?, maxSheets?, images?, charts?, notes?, tables?, pivotTables?, threadedComments?, protection?, formatExtensions? }`. Consulta [Maneja errores y límites](../guide/errors/). `StreamSheetRowsOptions` es `{ sheet?, maxPartBytes?, maxTotalBytes?, styles?, rowLayout? }`, y un `StreamedRow` es `{ index, cells, height?, hidden?, outlineLevel? }`, donde los tres últimos solo aparecen con `rowLayout: true`. Con `styles`, las filas son `StreamedRow<StyledCell>`: un `StyledCell` es un `ParsedCell` con `style?: CellStyle<ParsedBorder>`. Un `ParsedImage` es `{ data, extension, contentType, range, from, to?, width?, height?, name?, description? }`, donde `from` y `to` son `ImageAnchorPoint`: `{ col, row, colOffset, rowOffset }`. Un `ParsedChart` es un `ChartDefinition`, o `{ type: 'unknown' }` para un gráfico que no modela, más un `ChartPlacement`: `{ range, from, to?, width?, height?, name?, description? }`.

## Editar

`Workbook` carga, edita y guarda. `Workbook.create(parts?: WorkbookParts)`, `Workbook.fromBuffer(bytes, options?)` y `Workbook.fromFile(file, options?)` devuelven un libro; `toBuffer(options?)` y `toBlob(options?)` lo guardan y aceptan `ExcelWriterOptions`. Los métodos se enumeran en [Edita un libro](../guide/workbook/). `insertRows`, `deleteRows`, `insertColumns` y `deleteColumns` reciben `(sheet, index, count = 1)`, y `duplicateRow` recibe `(sheet, index, count = 1)` y copia la fila `index` debajo de sí misma. Consulta [Inserta y elimina filas y columnas](../guide/workbook/#inserta-y-elimina-filas-y-columnas). `getTableStyles()`, `setTableStyle(name, elements)` y `removeTableStyle(name)` mantienen los estilos de tabla del libro.

Las `options` de `fromBuffer` y `fromFile` son un `WorkbookLoadOptions`: los límites de `ExcelReaderOptions` más las `WorkbookParts`, `{ charts?, pivotTables?, threadedComments?, formatExtensions?, unknownParts? }`. Cada parte conserva una función y lleva su código, así que un `Workbook` sin ellas sigue siendo pequeño. Sin una parte, la carga descarta esa función, `addPivotTable` y `setThreadedComment` lanzan `INVALID_INPUT`, y `getPivotTables` y `getThreadedComments` devuelven `[]`. Un valor creado con otro helper lanza `INVALID_INPUT`. Consulta [Partes opcionales](../guide/workbook/#partes-opcionales).

| Helper | Firma | Pásalo como |
| --- | --- | --- |
| `workbookCharts` | `() => WorkbookChartsPart` | `charts`, para conservar los gráficos anclados a celdas. |
| `workbookPivotTables` | `() => WorkbookPivotTablesPart` | `pivotTables`, para conservar las tablas dinámicas y usar `addPivotTable`. |
| `workbookThreadedComments` | `() => WorkbookThreadedCommentsPart` | `threadedComments`, para conservar los comentarios encadenados y usar `setThreadedComment`. |
| `workbookFormatExtensions` | `() => WorkbookFormatExtensionsPart` | `formatExtensions`, para conservar las opciones de Excel 2010 de las barras de datos y los conjuntos de iconos. |
| `workbookUnknownParts` | `() => WorkbookUnknownPartsPart` | `unknownParts`, para conservar las partes que la biblioteca no modela, como las formas, los minigráficos, las segmentaciones, las tablas dinámicas que no puede reconstruir, el tema y las macros, y volver a escribirlas al guardar. |

`hasMacros` es `true` cuando el archivo se cargó con `workbookUnknownParts()` y tiene un proyecto VBA; entonces `toBuffer` escribe un paquete habilitado para macros, que hay que guardar como `.xlsm`. Consulta [Qué conserva un ciclo de ida y vuelta](../guide/workbook/#que-conserva-un-ciclo-de-ida-y-vuelta).

Para cambiar celdas de un archivo existente y dejar intactos todos los demás bytes, usa las funciones de plantilla. Consulta [Rellena una plantilla](../guide/templates/).

| Export | Firma | Notas |
| --- | --- | --- |
| `fillTemplate` | `(bytes, data: TemplateData, options?: FillTemplateOptions) => Uint8Array` | Sustituye los marcadores `{{nombre}}`. `TemplateData` asigna a cada nombre un `TemplateValue`: un `CellValue`, o un bloque `CellValue[][]`. |
| `patchWorkbook` | `(bytes, edits: PatchEdit[], options?) => Uint8Array` | Cada cambio es un `CellEdit`, `{ sheet, cell, value }` con `cell` como referencia A1, o un `LineEdit`: `{ sheet, duplicateRow, count? }`, `{ sheet, insertRows, count?, copyStyle? }` o `{ sheet, deleteRows, count? }` con el número de fila desde 1, o `{ sheet, insertColumns, count? }` o `{ sheet, deleteColumns, count? }` con una letra de columna. Consulta [Inserta y elimina filas y columnas](../guide/templates/#inserta-y-elimina-filas-y-columnas). |

`TemplateOptions` es `{ maxPartBytes?, maxTotalBytes? }`, los mismos límites que el lector. `FillTemplateOptions` añade `insertRows?`: con `true`, un bloque [repite su fila de plantilla](../guide/templates/#repite-una-fila-de-plantilla) en lugar de sobrescribir las filas de debajo.

## Objetos

| Export | Firma |
| --- | --- |
| `objectsToSheet` | `(rows, columns, options?) => ExcelData` |
| `objectsToStreamingSheet` | `(rows, columns, options?) => StreamingSheetInput` |

## Importar y exportar

| Export | Firma | Notas |
| --- | --- | --- |
| `readSheetWithSchema` | `(sheet, schema, options?) => { rows, errors }` | Filas con tipo más un `SchemaRowError` por cada celda que falla. `options` es `{ headerRow?, rowSchema? }`. Consulta [Importa y exporta](../guide/import-export/). |
| `tableToSheet` | `(table, options?) => ExcelData` | Una tabla HTML como entrada del escritor. `options` es `{ name?, raw?, headerStyle?, skipHidden? }`. |
| `sheetToCsv` | `(sheet, options?) => string` | CSV RFC 4180. `options` es `{ delimiter?, lineEnding?, bom?, escapeFormulas? }`. |
| `csvToRows` | `(text, options?) => CellValue[][]` | Lee CSV. `options` es `{ delimiter?, dynamicTyping? }`. |
| `formatCellValue` | `(value, numberFormat?, options?) => string` | El texto que muestra Excel para un valor con un formato de número: secciones, condiciones, fechas, horas, fracciones, notación científica e identificadores de formatos integrados. `numberFormat` es un código de formato o un identificador integrado; `options` es `{ date1904? }`. Un `Date` se lee como hora local. |
| `sheetToHtml` | `(sheet, options?) => string` | Una hoja leída como `<table>` HTML con el texto escapado y con formato, las celdas combinadas como `rowspan` y `colspan`, y enlaces para los hipervínculos `http`, `https` y `mailto`. `options` es `{ id?, editable?, header?, footer? }`. |
| `parseOds` | `(bytes, options?) => ParsedWorkbook` | Una hoja de cálculo OpenDocument (`.ods`) en el mismo `ParsedWorkbook` que `parseExcel`. `options` son las `ExcelReaderOptions`; `notes: readNotes()` lee los comentarios como notas. Consulta [Lee y escribe OpenDocument](../guide/import-export/#lee-y-escribe-opendocument-ods). |
| `parseOdsFromFile` | `(file, options?) => Promise<ParsedWorkbook>` | Lo mismo, desde un `File` o cualquier `Blob`. |
| `createOdsBuffer` | `(sheets: ExcelData[], options?: OdsWriterOptions) => Uint8Array` | La entrada de `ExcelWriter` como `.ods`. `OdsWriterOptions` es `{ creator?, title?, subject? }`. |
| `createOds` | `(sheets, options?) => Blob` | Lo mismo, como `Blob` con el tipo `ODS_CONTENT_TYPE`. |

## Tablas de datos

| Export | Firma | Notas |
| --- | --- | --- |
| `tanStackTableToSheet` | `(table, options?) => ExcelData` | Una tabla de TanStack Table v8 o v9 como entrada del escritor. `options` añade `rows?: 'all' \| 'page' \| 'selected'`. Consulta [Exporta una tabla de datos](../guide/data-grids/). |
| `agGridToSheet` | `(api, options?) => ExcelData` | Un `GridApi` de AG Grid. `options` añade `formatted?` y `selectedOnly?`. |
| `muiDataGridToSheet` | `(apiRef, options?) => ExcelData` | Un `apiRef` de MUI X Data Grid. `options` añade `formatted?` y `selectedOnly?`. Lanza `INVALID_INPUT` mientras `apiRef.current` sea `null`. |

Los tres tipos de opciones, `TanStackTableToSheetOptions`, `AgGridToSheetOptions` y `MuiDataGridToSheetOptions`, extienden `GridToSheetOptions`: `{ name?, headerStyle?, groupRows?, freezeHeader?, autoFilter?, autoWidth? }`. Las funciones aceptan cualquier objeto con los métodos que leen, descritos por `TanStackTableLike`, `TanStackColumnLike`, `TanStackRowLike`, `TanStackRowModelLike`, `AgGridApiLike`, `AgGridColumnLike`, `AgGridRowNodeLike`, `MuiDataGridApiRefLike`, `MuiDataGridApiLike` y `MuiDataGridColumnLike`.

## Entregar

| Export | Firma | Notas |
| --- | --- | --- |
| `downloadXlsx` | `(data, filename?) => void` | Solo en el navegador. Lanza `UNSUPPORTED` sin un `document`. |
| `xlsxResponse` | `(body, filename?, init?) => Promise<Response>` | Para servidores de estilo fetch. |
| `toReadableStream` | `(chunks) => ReadableStream<Uint8Array>` | Envuelve cualquier iterable asíncrono de bytes. |
| `XLSX_CONTENT_TYPE` | `string` | `application/vnd.openxmlformats-officedocument.spreadsheetml.sheet`. |
| `ODS_CONTENT_TYPE` | `string` | `application/vnd.oasis.opendocument.spreadsheet`. |
| `XLS_CONTENT_TYPE` | `string` | `application/vnd.ms-excel`, el tipo del `Blob` de `createXls`. |

## Compatibilidad con SheetJS

`excel-bridge/sheetjs` implementa la API de la Community Edition de SheetJS para `.xlsx`, `.xls` y CSV: `import * as XLSX from 'excel-bridge/sheetjs'`. Consulta [Migra desde SheetJS](../migrate/sheetjs/#cambia-el-import-y-conserva-el-codigo) para ver lo que cubre y lo que no.

| Export | Firma | Notas |
| --- | --- | --- |
| `read` | `(data, options?) => WorkBook` | Bytes de `.xlsx` o `.xls`, o CSV. `options.type` es `'array'`, `'buffer'`, `'base64'`, `'binary'`, `'string'` o `'file'`. Un `.xls` se lee con `parseXls`. |
| `readFile` | `(path, options?) => WorkBook` | Solo en Node.js. También se exporta como `readFileSync`. |
| `write` | `(workbook, options) => ArrayBuffer \| Uint8Array \| string` | `options.bookType` es `'xlsx'` (por defecto), `'xls'` o `'biff8'` (los dos se escriben con `createXlsBuffer`), o `'csv'`; `options.type` elige el valor devuelto. |
| `writeFile` | `(workbook, filename, options?) => void` | Escribe el archivo en Node.js y lo descarga en el navegador. El tipo de libro sale de la extensión. También se exporta como `writeFileSync`. |
| `writeXLSX`, `writeFileXLSX` | Como `write` y `writeFile` | Siempre `.xlsx`. |
| `utils` | Las funciones `utils` de SheetJS | `aoa_to_sheet`, `json_to_sheet`, `sheet_to_json`, `sheet_to_csv`, `sheet_to_html`, `book_new`, `book_append_sheet`, `encode_cell` y el resto. |
| `SSF` | `{ format, is_date, parse_date_code }` | `format` usa `formatCellValue`. |
| `set_fs`, `set_cptable` | `(module) => void` | `set_fs` da a `readFile` y `writeFile` un sistema de archivos; `set_cptable` no hace nada, porque el texto es UTF-8. |
| `parsedToSheetJs` | `(parsed: ParsedWorkbook, options?) => WorkBook` | Convierte la salida del lector en un objeto de libro de SheetJS. |
| `sheetJsToExcelData` | `(workbook, options?) => { sheets, options }` | Convierte un objeto de libro de SheetJS en la entrada de `ExcelWriter`. |

Los tipos usan los nombres de SheetJS: `WorkBook`, `WorkSheet`, `CellObject`, `CellAddress`, `Range`, `ColInfo`, `RowInfo`, `ParsingOptions`, `WritingOptions`, `Sheet2JSONOpts`, `Sheet2CSVOpts`, `Sheet2HTMLOpts` y el resto.

El paquete también instala un comando `excel-bridge`. `npx excel-bridge migrate-sheetjs [paths...] [--write]` reescribe los imports de SheetJS a `excel-bridge/sheetjs`; consulta [Reescribe los imports con el codemod](../migrate/sheetjs/#reescribe-los-imports-con-el-codemod).

## Web Worker

`excel-bridge/worker` ejecuta `ExcelReader` y `ExcelWriter` en un Web Worker: `import { parseExcelInWorker } from 'excel-bridge/worker'`. Consulta [Lee y escribe en un Web Worker](../guide/streaming/#lee-y-escribe-en-un-web-worker).

| Export | Firma | Notas |
| --- | --- | --- |
| `parseExcelInWorker` | `(input, options?: ParseInWorkerOptions) => Promise<ParsedWorkbook>` | `input` es un `Blob`, un `File`, un `Uint8Array` o un `ArrayBuffer`. |
| `createWorkbookInWorker` | `(sheets: ExcelData[], options?: CreateInWorkerOptions) => Promise<Uint8Array>` | La misma entrada que `createWorkbookBuffer` de `ExcelWriter`. |
| `terminateExcelWorker` | `() => void` | Detiene los workers y rechaza las llamadas que estaban ejecutando. |

`WorkerOptions` es `{ workerUrl?, fallback? }`. `ParseInWorkerOptions` es `ExcelReaderOptions` y `WorkerOptions` más `transfer?`, y `CreateInWorkerOptions` es `ExcelWriterOptions` sin `transform`, más `WorkerOptions`. `excel-bridge/worker-script` es el worker en un solo archivo, para `workerUrl`.

## Errores

| Export | Notas |
| --- | --- |
| `ExcelBridgeError` | Extiende `Error`. Tiene `code` (`ExcelBridgeErrorCode`), un `limit` opcional (`ReaderLimitName`) y `cause`. |
| `isExcelBridgeError` | `(error) => error is ExcelBridgeError`. Prefiérelo a `instanceof`. |

## Funciones auxiliares

| Export | Firma |
| --- | --- |
| `coordinateToIndex` | `(coordinate) => { row, col }`, así que `"A1"` es `{ row: 0, col: 0 }`. |
| `indexToCoordinate` | `(row, col) => string`, así que `(0, 0)` es `"A1"`. |
| `dateToExcelSerial` | `(date) => number` |
| `excelSerialToDate` | `(serial) => Date` |
| `isDate` | `(value) => value is Date`, verdadero solo para un `Date` válido. |
| `calculateColumnWidths` | `(data) => number[]`, los anchos que usaría `autoWidth`. |
| `EXCEL_LIMITS` | Los límites propios de Excel: filas, columnas, longitud de celda, hipervínculos. |
| `NUMBER_FORMATS` | Códigos de `numberFormat` comunes. Consulta [Formatos numéricos predefinidos](../guide/styling/#formatos-numericos-predefinidos). |
| `currencyFormat` | `(symbol, options?) => string`, un código de formato de moneda. |

## ExcelBridge

`ExcelBridge` reúne `read`, `readFromFile`, `write`, `writeBuffer`, `Reader`, `Writer`, `Workbook`, `coordinateToIndex` y `indexToCoordinate` en un solo objeto. Sirve para scripts y prototipos.

> [!NOTE]
> Los empaquetadores conservan un objeto completo, así que incluso una sola llamada a `ExcelBridge.write` incluye también el lector. En el código del navegador, importa las exportaciones con nombre.

## Tipos

Los tipos que más usarás. Todos los tipos se exportan desde la raíz del paquete.

```ts title="values.d.ts" check=false
type CellValue =
  | string | number | boolean | Date | null | undefined
  | FormulaCell | TextCell | ErrorCell | RichTextCell;

interface FormulaCell { formula: string; result?: FormulaResult }
type FormulaResult = string | number | boolean | Date | ErrorCell;
interface TextCell { text: string }
interface ErrorCell { error: ExcelErrorValue }
type ExcelErrorValue = '#NULL!' | '#DIV/0!' | '#VALUE!' | '#REF!' | '#NAME?' | '#NUM!' | '#N/A';
interface RichTextCell { richText: RichTextRun[] }
interface RichTextRun {
  text: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string;
  fontSize?: number;
  fontName?: string;
}
```

```ts title="sheets.d.ts" check=false
interface ExcelData {
  data: CellValue[][];
  styles?: Record<string, CellStyle>;
  validations?: CellValidation[];
  mergeCells?: string[];
  conditionalFormats?: ConditionalFormat[];
  hyperlinks?: Hyperlink[];
  images?: SheetImage[];
  charts?: SheetChart[];
  notes?: SheetNote[];
  tables?: SheetTable[];
  threadedComments?: SheetThreadedComment[];
  pivotTables?: SheetPivotTable[];
  options?: SheetOptions;
}

interface SheetOptions extends SheetLayout {
  name?: string;
  state?: 'visible' | 'hidden' | 'veryHidden';
  autoWidth?: boolean;
  autoFilter?: AutoFilter;
  view?: SheetViewPart;
  pageSetup?: PageSetupPart;
  protection?: SheetProtectionPart;
}

interface SheetLayout {
  freezePane?: { row?: number; col?: number };
  columnWidths?: number[];
  rowHeights?: Record<number, number>;
  hiddenRows?: number[];
  hiddenColumns?: number[];
}

interface StreamingSheetInput extends SheetLayout {
  name?: string;
  rows: Iterable<CellValue[]> | AsyncIterable<CellValue[]>;
  styles?: Record<string, CellStyle>;
  mergeCells?: string[];
  autoFilter?: AutoFilter;
  hyperlinks?: Hyperlink[];
  images?: SheetImage[];
  view?: SheetViewPart;
  pageSetup?: PageSetupPart;
  protection?: SheetProtectionPart;
}
```

```ts title="styles.d.ts" check=false
interface CellStyle<Border extends CellBorder = CellBorder> {
  background?: string;
  border?: Border;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string;
  fontSize?: number;
  fontName?: string;
  align?: 'left' | 'center' | 'right';
  verticalAlign?: 'top' | 'middle' | 'bottom';
  wrapText?: boolean;
  textRotation?: number;
  indent?: number;
  shrinkToFit?: boolean;
  numberFormat?: string;
  locked?: boolean;
  hidden?: boolean;
}

type CellBorder = boolean | BorderSide | BorderSides;
type BorderSide = BorderStyleName | BorderLine;
interface BorderLine { style: BorderStyleName; color?: string }
type BorderSides = {
  left?: BorderSide; right?: BorderSide; top?: BorderSide; bottom?: BorderSide;
  diagonal?: BorderSide; diagonalUp?: boolean; diagonalDown?: boolean;
};
type BorderStyleName =
  | 'thin' | 'medium' | 'thick' | 'dashed' | 'dotted' | 'double' | 'hair'
  | 'mediumDashed' | 'dashDot' | 'mediumDashDot' | 'dashDotDot' | 'mediumDashDotDot'
  | 'slantDashDot';
```

```ts title="parsed.d.ts" check=false
type ParsedCell =
  | ParsedStringCell | ParsedNumberCell | ParsedBooleanCell
  | ParsedDateCell | ParsedErrorCell | ParsedEmptyCell;

interface ParsedCellBase {
  coordinate: string;
  rowIndex: number;
  columnIndex: number;
  formula?: string;
}

interface ParsedStringCell extends ParsedCellBase { type: 'string'; value: string; richText?: RichTextRun[] }
interface ParsedNumberCell extends ParsedCellBase { type: 'number'; value: number }
interface ParsedErrorCell extends ParsedCellBase { type: 'error'; value: ExcelErrorValue | (string & {}) }

interface ParsedSheet extends SheetLayout {
  name: string;
  data: ParsedRow[];
  validations: CellValidation[];
  state?: 'hidden' | 'veryHidden';
  styles?: Record<string, CellStyle<ParsedBorder>>;
  mergeCells?: string[];
  conditionalFormats?: ConditionalFormat[];
  autoFilter?: AutoFilter;
  hyperlinks?: Hyperlink[];
  images?: ParsedImage[];
  charts?: ParsedChart[];
  notes?: Note[];
  tables?: TableDefinition[];
  pivotTables?: ParsedPivotTable[];
  threadedComments?: ThreadedComment[];
  protection?: SheetProtection;
}

interface ParsedWorkbook {
  sheets: ParsedSheet[];
  definedNames?: DefinedNameInput[];
  tableStyles?: TableStyleDefinition[];
  protection?: WorkbookProtection;
  date1904?: boolean;
  metadata: { created?: string; modified?: string; creator?: string; title?: string; subject?: string };
}
```

Las otras formas de celda, `ParsedBooleanCell`, `ParsedDateCell` y `ParsedEmptyCell`, siguen la tabla de [Lee un libro](../guide/reading/). `ParsedRow` es un arreglo de `ParsedCell`. `ParsedBorder` es `true` o `BorderLines`, un objeto con una entrada `BorderLine` por cada lado que tiene línea, más `diagonal`, `diagonalUp` y `diagonalDown` cuando la celda tiene una línea diagonal.

`ConditionalFormat` es un `CellValueConditionalFormat`, `ExpressionConditionalFormat`, `ColorScaleConditionalFormat`, `DataBarConditionalFormat` (`{ type: 'dataBar', range }` más las `DataBarOptions`: `color?`, `min?`, `max?`, `showValue?`, `gradient?`, `borderColor?`, `negativeFillColor?`, `negativeBorderColor?`, `axisColor?`, `axisPosition?`, `direction?`, `minLength?`, `maxLength?`) o `IconSetConditionalFormat` (`{ type: 'iconSet', range }` más las `IconSetOptions`: `iconSet: IconSetName`, `thresholds?`, `reverse?`, `showValue?`, `icons?: IconSetIcon[]`). Un `ConditionalFormatThreshold` es `{ type: 'min' | 'max' }` o `{ type: 'num' | 'percent' | 'percentile' | 'formula', value }`; el `DataBarThreshold` de una barra de datos agrega `{ type: 'autoMin' | 'autoMax' }`. Un `IconSetIcon` es `{ set: IconSetName | 'NoIcons', index }`. Consulta [Agrega reglas](../guide/rules/).

### Todos los demás tipos

`AutoFilter`, `BorderLines`, `BorderSideName`, `CellValidation`, `CellValueConditionalFormat`, `ChartAxis`, `ChartDataLabels`, `ChartDefinition`, `ChartLegendPosition`, `ChartOptions`, `ChartPlacement`, `ChartSeries`, `ChartSeriesName`, `ChartType`, `ColorScaleConditionalFormat`, `ConditionalFormat`, `ConditionalFormatExtension`, `ConditionalFormatOperator`, `ConditionalFormatStyle`, `ConditionalFormatThreshold`, `ConditionalFormatValue`, `CsvToRowsOptions`, `CurrencyFormatOptions`, `DataBarAxisPosition`, `DataBarConditionalFormat`, `DataBarDirection`, `DataBarOptions`, `DataBarThreshold`, `DataValidationOperator`, `DataValidationType`, `DefinedNameInput`, `DefinedNamesPart`, `DeleteColumnsEdit`, `DeleteRowsEdit`, `DuplicateRowEdit`, `ExcelBridgeErrorCode`, `ExcelBridgeErrorOptions`, `ExcelReaderOptions`, `ExcelWriterOptions`, `ExpressionConditionalFormat`, `ExternalHyperlink`, `FormatCellValueOptions`, `FormatExtensionSheet`, `FormattableValue`, `HtmlTableCellLike`, `HtmlTableLike`, `HtmlTableRowLike`, `Hyperlink`, `HyperlinkOptions`, `IconSetConditionalFormat`, `IconSetIcon`, `IconSetName`, `IconSetOptions`, `ImageAnchorPoint`, `ImageOptions`, `ImportSchema`, `InferSchemaRow`, `InsertColumnsEdit`, `InsertRowsEdit`, `InternalHyperlink`, `LineEdit`, `Note`, `NoteOptions`, `ObjectCellValue`, `ObjectsToSheetOptions`, `ObjectsToStreamingSheetOptions`, `PackageParts`, `PageMargins`, `PageSetup`, `PageSetupPart`, `PaperSize`, `ParsedChart`, `ParsedImage`, `ParsedPivotTable`, `PasswordHash`, `PatchEdit`, `PivotSummarize`, `PivotTableDefinition`, `PivotTableOptions`, `PivotTableStyle`, `PivotValueField`, `ReadChartsPart`, `ReadColumn`, `ReaderLimitName`, `ReadFormatExtensionsPart`, `ReadImagesPart`, `ReadNotesPart`, `ReadPivotTablesPart`, `ReadProtectionPart`, `ReadSheetWithSchemaOptions`, `ReadStreamStylesPart`, `ReadTablesPart`, `ReadThreadedCommentsPart`, `SchemaField`, `SchemaFieldType`, `SchemaReadResult`, `SchemaRowError`, `SchemaRowErrorReason`, `SheetChart`, `SheetImage`, `SheetNote`, `SheetPivotTable`, `SheetProtection`, `SheetProtectionPart`, `SheetRules`, `SheetRulesPart`, `SheetState`, `SheetTable`, `SheetThreadedComment`, `SheetToCsvOptions`, `SheetToHtmlOptions`, `SheetToObjectsOptions`, `SheetView`, `SheetViewPart`, `SpreadsheetFormat`, `StandardSchemaIssue`, `StandardSchemaResult`, `StandardSchemaV1`, `StreamingColumn`, `StyledCell`, `TableDefinition`, `TableOptions`, `TableStyle`, `TableStyleBorder`, `TableStyleBorderSides`, `TableStyleDefinition`, `TableStyleElement`, `TableStyleElementName`, `TableStyleElements`, `TableStylePart`, `TableToSheetOptions`, `ThreadedComment`, `ThreadedCommentOptions`, `ThreadedCommentReply`, `TotalsRowFunction`, `TotalsRowValue`, `WorkbookChartsPart`, `WorkbookFormatExtensionsPart`, `WorkbookLoadOptions`, `WorkbookMetadata`, `WorkbookParts`, `WorkbookPivotTablesPart`, `WorkbookProtection`, `WorkbookProtectionPart`, `WorkbookThreadedCommentsPart`, `WorkbookUnknownPartsPart`, `WriteColumn` y `XlsWriterOptions`.
