---
title: Referencia de la API
description: Todas las exportaciones de excel-bridge con su firma, agrupadas según para qué las usas.
group: Referencia
groupOrder: 3
order: 1
---

# Referencia de la API

Todo viene de la raíz del paquete: `import { ExcelWriter } from 'excel-bridge'`. Importa la clase o función que necesites y tu empaquetador incluye solo esa parte. La capa de compatibilidad con SheetJS es una entrada aparte, `excel-bridge/sheetjs`: consulta [Compatibilidad con SheetJS](#compatibilidad-con-sheetjs).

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
| `sheetView` | `(view) => SheetViewPart` | Valida un `SheetView` para `options.view`. Consulta [Define el diseño de las hojas](../guide/layout/#vista-de-la-hoja). |
| `pageSetup` | `(setup) => PageSetupPart` | Valida un `PageSetup` para `options.pageSetup`. Consulta [Impresión](../guide/layout/#impresion). |
| `definedNames` | `(names) => DefinedNamesPart` | Valida los nombres para la opción `definedNames` del escritor. Consulta [Nombres definidos](../guide/layout/#nombres-definidos). |
| `note` | `(cell, text, options?: NoteOptions) => SheetNote` | Una nota para las `notes` de una hoja. `NoteOptions` es `{ author?, width?, height?, visible? }`. Consulta [Notas, tablas y protección](../guide/notes-tables/). |
| `table` | `(range, options: TableOptions) => SheetTable` | Una tabla de Excel para las `tables` de una hoja. `TableOptions` es `{ name, style?, showRowStripes?, showColumnStripes?, showFirstColumn?, showLastColumn?, totalsRow? }`. |
| `sheetProtection` | `(protection?: SheetProtection) => SheetProtectionPart` | Protege una hoja, para `options.protection`. Consulta [Protege una hoja](../guide/notes-tables/#protege-una-hoja). |
| `workbookProtection` | `(protection?: WorkbookProtection) => WorkbookProtectionPart` | Protege la estructura del libro, para la opción `protection` del escritor. |

`ExcelWriterOptions` es `{ creator?, title?, subject?, sharedStrings?, definedNames?, protection?, transform? }`. `transform` es `(parts: PackageParts) => void`, donde `PackageParts` es un `Map<string, string | Uint8Array>` con todas las partes antes de comprimirlas. Cada hoja es un `ExcelData`: `data` más, de forma opcional, `styles`, `validations`, `mergeCells`, `conditionalFormats`, `hyperlinks`, `images`, `notes`, `tables` y `options`.

`SheetProtection` es `{ password?, passwordHash?, selectLockedCells?, selectUnlockedCells?, formatCells?, formatColumns?, formatRows?, insertColumns?, insertRows?, insertHyperlinks?, deleteColumns?, deleteRows?, sort?, autoFilter?, pivotTables?, objects?, scenarios? }`, y `WorkbookProtection` es `{ password?, passwordHash?, lockStructure?, lockWindows? }`. `passwordHash` son cuatro dígitos hexadecimales o un `PasswordHash`, `{ algorithmName, hashValue, saltValue, spinCount }`. Una `Note` es `{ cell, text, author?, width?, height?, visible? }`, y una `TableDefinition` es `TableOptions` más `range`. `TableStyle` es `` `TableStyleLight${number}` ``, `` `TableStyleMedium${number}` `` o `` `TableStyleDark${number}` ``, y `TotalsRowFunction` es `'sum' | 'average' | 'count' | 'countNums' | 'max' | 'min' | 'stdDev' | 'var'`.

## Leer

| Export | Firma | Notas |
| --- | --- | --- |
| `ExcelReader` | `new ExcelReader(options?)` | `parseFromBuffer(bytes): ParsedWorkbook`, `parseFromFile(file): Promise<ParsedWorkbook>`. |
| `parseExcel` | `(bytes, options?) => ParsedWorkbook` | Lo mismo que `parseFromBuffer`, como función. `bytes` es un `Uint8Array` o un `ArrayBuffer`. |
| `streamSheetRows` | `(input, options?) => AsyncGenerator<StreamedRow>` | Una hoja, fila por fila, para archivos grandes. `input` es un `Uint8Array`, un `ArrayBuffer`, un `Blob`, un `ReadableStream<Uint8Array>` o un `AsyncIterable<Uint8Array>`, como un stream de archivo de Node.js. Consulta [Lee un archivo grande fila por fila](../guide/reading/#lee-un-archivo-grande-fila-por-fila). |
| `readImages` | `() => ReadImagesPart` | Pásalo como `images` a `ExcelReader` o a `parseExcel` para leer las imágenes de cada hoja. Consulta [Lee imágenes](../guide/images/#lee-imagenes). |
| `readNotes` | `() => ReadNotesPart` | Pásalo como `notes` para leer las notas de cada hoja. Consulta [Lee notas, tablas y protección](../guide/notes-tables/#lee-notas-tablas-y-proteccion). |
| `readTables` | `() => ReadTablesPart` | Pásalo como `tables` para leer las tablas de Excel de cada hoja. |
| `readProtection` | `() => ReadProtectionPart` | Pásalo como `protection` para leer la protección de hojas y del libro. |
| `parseXls` | `(bytes, options?) => ParsedWorkbook` | Un `.xls` de Excel 97-2003 (BIFF8) en el mismo `ParsedWorkbook`. `options` son las `ExcelReaderOptions`. Consulta [Lee un archivo .xls antiguo](../guide/reading/#lee-un-archivo-xls-antiguo). |
| `parseXlsFromFile` | `(file, options?) => Promise<ParsedWorkbook>` | Lo mismo, desde un `File` o cualquier `Blob`. |
| `detectSpreadsheetFormat` | `(bytes) => SpreadsheetFormat` | `'xlsx'` para la firma de un ZIP, `'xls'` para la firma de un archivo compuesto y `'unknown'` en los demás casos. |
| `sheetToObjects` | `(sheet, options?) => Row[]` | Una hoja como objetos con tipo. Consulta [Filas como objetos](../guide/objects/). |
| `isExcelErrorValue` | `(value) => value is ExcelErrorValue` | Verdadero para los siete valores de error clásicos. |

`ExcelReaderOptions` es `{ maxCells?, maxPartBytes?, maxTotalBytes?, maxSheets?, images?, notes?, tables?, protection? }`. Consulta [Maneja errores y límites](../guide/errors/). `StreamSheetRowsOptions` es `{ sheet?, maxPartBytes?, maxTotalBytes? }`, y un `StreamedRow` es `{ index, cells }`. Un `ParsedImage` es `{ data, extension, contentType, range, from, to?, width?, height?, name?, description? }`, donde `from` y `to` son `ImageAnchorPoint`: `{ col, row, colOffset, rowOffset }`.

## Editar

`Workbook` carga, edita y guarda. `Workbook.create()`, `Workbook.fromBuffer(bytes, options?)` y `Workbook.fromFile(file, options?)` devuelven un libro; `toBuffer(options?)` y `toBlob(options?)` lo guardan y aceptan `ExcelWriterOptions`. Los métodos se enumeran en [Edita un libro](../guide/workbook/). `insertRows`, `deleteRows`, `insertColumns` y `deleteColumns` reciben `(sheet, index, count = 1)`, y `duplicateRow` recibe `(sheet, index, count = 1)` y copia la fila `index` debajo de sí misma. Consulta [Inserta y elimina filas y columnas](../guide/workbook/#inserta-y-elimina-filas-y-columnas).

Para cambiar celdas de un archivo existente y conservar todas las demás partes, como imágenes, gráficos y configuración de impresión, usa las funciones de plantilla. Consulta [Rellena una plantilla](../guide/templates/).

| Export | Firma | Notas |
| --- | --- | --- |
| `fillTemplate` | `(bytes, data: TemplateData, options?: FillTemplateOptions) => Uint8Array` | Sustituye los marcadores `{{nombre}}`. `TemplateData` asigna a cada nombre un `TemplateValue`: un `CellValue`, o un bloque `CellValue[][]`. |
| `patchWorkbook` | `(bytes, edits, options?) => Uint8Array` | Cada cambio es un `CellEdit`, `{ sheet, cell, value }` con `cell` como referencia A1, o un `DuplicateRowEdit`, `{ sheet, duplicateRow, count? }` con el número de fila desde 1. |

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

## Compatibilidad con SheetJS

`excel-bridge/sheetjs` implementa la API de la Community Edition de SheetJS para `.xlsx` y CSV: `import * as XLSX from 'excel-bridge/sheetjs'`. Consulta [Migra desde SheetJS](../migrate/sheetjs/#cambia-el-import-y-conserva-el-codigo) para ver lo que cubre y lo que no.

| Export | Firma | Notas |
| --- | --- | --- |
| `read` | `(data, options?) => WorkBook` | Bytes de `.xlsx` o CSV. `options.type` es `'array'`, `'buffer'`, `'base64'`, `'binary'`, `'string'` o `'file'`. Un archivo `.xls` antiguo lanza `UNSUPPORTED`. |
| `readFile` | `(path, options?) => WorkBook` | Solo en Node.js. También se exporta como `readFileSync`. |
| `write` | `(workbook, options) => ArrayBuffer \| Uint8Array \| string` | `options.bookType` es `'xlsx'` (por defecto) o `'csv'`; `options.type` elige el valor devuelto. |
| `writeFile` | `(workbook, filename, options?) => void` | Escribe el archivo en Node.js y lo descarga en el navegador. El tipo de libro sale de la extensión. También se exporta como `writeFileSync`. |
| `writeXLSX`, `writeFileXLSX` | Como `write` y `writeFile` | Siempre `.xlsx`. |
| `utils` | Las funciones `utils` de SheetJS | `aoa_to_sheet`, `json_to_sheet`, `sheet_to_json`, `sheet_to_csv`, `sheet_to_html`, `book_new`, `book_append_sheet`, `encode_cell` y el resto. |
| `SSF` | `{ format, is_date, parse_date_code }` | `format` usa `formatCellValue`. |
| `set_fs`, `set_cptable` | `(module) => void` | `set_fs` da a `readFile` y `writeFile` un sistema de archivos; `set_cptable` no hace nada, porque el texto es UTF-8. |
| `parsedToSheetJs` | `(parsed: ParsedWorkbook, options?) => WorkBook` | Convierte la salida del lector en un objeto de libro de SheetJS. |
| `sheetJsToExcelData` | `(workbook, options?) => { sheets, options }` | Convierte un objeto de libro de SheetJS en la entrada de `ExcelWriter`. |

Los tipos usan los nombres de SheetJS: `WorkBook`, `WorkSheet`, `CellObject`, `CellAddress`, `Range`, `ColInfo`, `RowInfo`, `ParsingOptions`, `WritingOptions`, `Sheet2JSONOpts`, `Sheet2CSVOpts`, `Sheet2HTMLOpts` y el resto.

El paquete también instala un comando `excel-bridge`. `npx excel-bridge migrate-sheetjs [paths...] [--write]` reescribe los imports de SheetJS a `excel-bridge/sheetjs`; consulta [Reescribe los imports con el codemod](../migrate/sheetjs/#reescribe-los-imports-con-el-codemod).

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
  notes?: SheetNote[];
  tables?: SheetTable[];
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
  notes?: Note[];
  tables?: TableDefinition[];
  protection?: SheetProtection;
}

interface ParsedWorkbook {
  sheets: ParsedSheet[];
  definedNames?: DefinedNameInput[];
  protection?: WorkbookProtection;
  date1904?: boolean;
  metadata: { created?: string; modified?: string; creator?: string; title?: string; subject?: string };
}
```

Las otras formas de celda, `ParsedBooleanCell`, `ParsedDateCell` y `ParsedEmptyCell`, siguen la tabla de [Lee un libro](../guide/reading/). `ParsedRow` es un arreglo de `ParsedCell`. `ParsedBorder` es `true` o `BorderLines`, un objeto con una entrada `BorderLine` por cada lado que tiene línea, más `diagonal`, `diagonalUp` y `diagonalDown` cuando la celda tiene una línea diagonal.

`ConditionalFormat` es un `CellValueConditionalFormat`, `ExpressionConditionalFormat`, `ColorScaleConditionalFormat`, `DataBarConditionalFormat` (`{ type: 'dataBar', range, color?, min?, max?, showValue? }`) o `IconSetConditionalFormat` (`{ type: 'iconSet', range, iconSet: IconSetName, thresholds?, reverse?, showValue? }`). Un `ConditionalFormatThreshold` es `{ type: 'min' | 'max' }` o `{ type: 'num' | 'percent' | 'percentile' | 'formula', value }`. Consulta [Agrega reglas](../guide/rules/).

### Todos los demás tipos

`AutoFilter`, `BorderLines`, `BorderSideName`, `CellValidation`, `CellValueConditionalFormat`, `ColorScaleConditionalFormat`, `ConditionalFormat`, `ConditionalFormatOperator`, `ConditionalFormatStyle`, `ConditionalFormatThreshold`, `ConditionalFormatValue`, `CsvToRowsOptions`, `CurrencyFormatOptions`, `DataBarConditionalFormat`, `DataValidationOperator`, `DataValidationType`, `DefinedNameInput`, `DefinedNamesPart`, `ExcelBridgeErrorCode`, `ExcelBridgeErrorOptions`, `ExcelReaderOptions`, `ExcelWriterOptions`, `ExpressionConditionalFormat`, `ExternalHyperlink`, `FormatCellValueOptions`, `FormattableValue`, `HtmlTableCellLike`, `HtmlTableLike`, `HtmlTableRowLike`, `Hyperlink`, `HyperlinkOptions`, `IconSetConditionalFormat`, `IconSetName`, `ImageAnchorPoint`, `ImageOptions`, `ImportSchema`, `InferSchemaRow`, `InternalHyperlink`, `Note`, `NoteOptions`, `ObjectCellValue`, `ObjectsToSheetOptions`, `ObjectsToStreamingSheetOptions`, `PackageParts`, `PageMargins`, `PageSetup`, `PageSetupPart`, `PaperSize`, `ParsedImage`, `PasswordHash`, `ReadColumn`, `ReaderLimitName`, `ReadImagesPart`, `ReadNotesPart`, `ReadProtectionPart`, `ReadSheetWithSchemaOptions`, `ReadTablesPart`, `SchemaField`, `SchemaFieldType`, `SchemaReadResult`, `SchemaRowError`, `SchemaRowErrorReason`, `SheetImage`, `SheetNote`, `SheetProtection`, `SheetProtectionPart`, `SheetState`, `SheetTable`, `SheetToCsvOptions`, `SheetToHtmlOptions`, `SheetToObjectsOptions`, `SheetView`, `SheetViewPart`, `SpreadsheetFormat`, `StandardSchemaIssue`, `StandardSchemaResult`, `StandardSchemaV1`, `StreamingColumn`, `TableDefinition`, `TableOptions`, `TableStyle`, `TableToSheetOptions`, `TotalsRowFunction`, `WorkbookMetadata`, `WorkbookProtection`, `WorkbookProtectionPart` y `WriteColumn`.
