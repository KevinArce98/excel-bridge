---
title: Referencia de la API
description: Todas las exportaciones de excel-bridge con su firma, agrupadas según para qué las usas.
group: Referencia
groupOrder: 3
order: 1
---

# Referencia de la API

Todo viene de la raíz del paquete: `import { ExcelWriter } from 'excel-bridge'`. Importa la clase o función que necesites y tu empaquetador incluye solo esa parte.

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

`ExcelWriterOptions` es `{ creator?, title?, subject?, sharedStrings?, definedNames? }`. Cada hoja es un `ExcelData`: `data` más, de forma opcional, `styles`, `validations`, `mergeCells`, `conditionalFormats`, `hyperlinks`, `images` y `options`.

## Leer

| Export | Firma | Notas |
| --- | --- | --- |
| `ExcelReader` | `new ExcelReader(options?)` | `parseFromBuffer(bytes): ParsedWorkbook`, `parseFromFile(file): Promise<ParsedWorkbook>`. |
| `parseExcel` | `(bytes, options?) => ParsedWorkbook` | Lo mismo que `parseFromBuffer`, como función. `bytes` es un `Uint8Array` o un `ArrayBuffer`. |
| `streamSheetRows` | `(input, options?) => AsyncGenerator<StreamedRow>` | Una hoja, fila por fila, para archivos grandes. `input` es un `Uint8Array`, un `ArrayBuffer` o un `Blob`. Consulta [Lee un archivo grande fila por fila](../guide/reading/#lee-un-archivo-grande-fila-por-fila). |
| `sheetToObjects` | `(sheet, options?) => Row[]` | Una hoja como objetos con tipo. Consulta [Filas como objetos](../guide/objects/). |
| `isExcelErrorValue` | `(value) => value is ExcelErrorValue` | Verdadero para los siete valores de error clásicos. |

`ExcelReaderOptions` es `{ maxCells?, maxPartBytes?, maxTotalBytes?, maxSheets? }`. Consulta [Maneja errores y límites](../guide/errors/). `StreamSheetRowsOptions` es `{ sheet?, maxPartBytes? }`, y un `StreamedRow` es `{ index, cells }`.

## Editar

`Workbook` carga, edita y guarda. `Workbook.create()`, `Workbook.fromBuffer(bytes, options?)` y `Workbook.fromFile(file, options?)` devuelven un libro; `toBuffer()` y `toBlob()` lo guardan. Los métodos se enumeran en [Edita un libro](../guide/workbook/).

Para cambiar celdas de un archivo existente y conservar todas las demás partes, como imágenes, gráficos y configuración de impresión, usa las funciones de plantilla. Consulta [Rellena una plantilla](../guide/templates/).

| Export | Firma | Notas |
| --- | --- | --- |
| `fillTemplate` | `(bytes, data: TemplateData, options?) => Uint8Array` | Sustituye los marcadores `{{nombre}}`. `TemplateData` asigna a cada nombre un `TemplateValue`: un `CellValue`, o un bloque `CellValue[][]`. |
| `patchWorkbook` | `(bytes, edits: CellEdit[], options?) => Uint8Array` | `CellEdit` es `{ sheet, cell, value }`, con `cell` como referencia A1. |

`TemplateOptions` es `{ maxPartBytes?, maxTotalBytes? }`, los mismos límites que el lector.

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

## Entregar

| Export | Firma | Notas |
| --- | --- | --- |
| `downloadXlsx` | `(data, filename?) => void` | Solo en el navegador. Lanza `UNSUPPORTED` sin un `document`. |
| `xlsxResponse` | `(body, filename?, init?) => Promise<Response>` | Para servidores de estilo fetch. |
| `toReadableStream` | `(chunks) => ReadableStream<Uint8Array>` | Envuelve cualquier iterable asíncrono de bytes. |
| `XLSX_CONTENT_TYPE` | `string` | `application/vnd.openxmlformats-officedocument.spreadsheetml.sheet`. |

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
  | FormulaCell | TextCell | ErrorCell;

interface FormulaCell { formula: string; result?: FormulaResult }
type FormulaResult = string | number | boolean | Date | ErrorCell;
interface TextCell { text: string }
interface ErrorCell { error: ExcelErrorValue }
type ExcelErrorValue = '#NULL!' | '#DIV/0!' | '#VALUE!' | '#REF!' | '#NAME?' | '#NUM!' | '#N/A';
```

```ts title="sheets.d.ts" check=false
interface ExcelData {
  data: CellValue[][];
  styles?: Record<string, CellStyle>;
  validations?: CellValidation[];
  mergeCells?: string[];
  conditionalFormats?: ConditionalFormat[];
  hyperlinks?: Hyperlink[];
  options?: SheetOptions;
}

interface SheetOptions extends SheetLayout {
  name?: string;
  state?: 'visible' | 'hidden' | 'veryHidden';
  autoWidth?: boolean;
  autoFilter?: AutoFilter;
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
}
```

```ts title="styles.d.ts" check=false
interface CellStyle<Border extends CellBorder = CellBorder> {
  background?: string;
  border?: Border;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  color?: string;
  fontSize?: number;
  fontName?: string;
  align?: 'left' | 'center' | 'right';
  verticalAlign?: 'top' | 'middle' | 'bottom';
  wrapText?: boolean;
  numberFormat?: string;
}

type CellBorder = boolean | BorderSide | BorderSides;
type BorderSide = BorderStyleName | BorderLine;
interface BorderLine { style: BorderStyleName; color?: string }
type BorderSides = { left?: BorderSide; right?: BorderSide; top?: BorderSide; bottom?: BorderSide };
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
}

interface ParsedWorkbook {
  sheets: ParsedSheet[];
  metadata: { created?: string; modified?: string; creator?: string; title?: string; subject?: string };
}
```

Las otras formas de celda, `ParsedStringCell`, `ParsedBooleanCell`, `ParsedDateCell` y `ParsedEmptyCell`, siguen la tabla de [Lee un libro](../guide/reading/). `ParsedRow` es un arreglo de `ParsedCell`. `ParsedBorder` es `true` o `BorderLines`, un objeto con una entrada `BorderLine` por cada lado que tiene línea.

### Todos los demás tipos

`AutoFilter`, `BorderLines`, `BorderSideName`, `CellValidation`, `CellValueConditionalFormat`, `ColorScaleConditionalFormat`, `ConditionalFormat`, `ConditionalFormatOperator`, `ConditionalFormatStyle`, `ConditionalFormatValue`, `CsvToRowsOptions`, `CurrencyFormatOptions`, `DataValidationOperator`, `DataValidationType`, `DefinedNameInput`, `DefinedNamesPart`, `ExcelBridgeErrorCode`, `ExcelBridgeErrorOptions`, `ExcelReaderOptions`, `ExcelWriterOptions`, `ExpressionConditionalFormat`, `ExternalHyperlink`, `HtmlTableCellLike`, `HtmlTableLike`, `HtmlTableRowLike`, `Hyperlink`, `HyperlinkOptions`, `ImageOptions`, `ImportSchema`, `InferSchemaRow`, `InternalHyperlink`, `ObjectCellValue`, `ObjectsToSheetOptions`, `ObjectsToStreamingSheetOptions`, `PageMargins`, `PageSetup`, `PageSetupPart`, `PaperSize`, `ReadColumn`, `ReaderLimitName`, `ReadSheetWithSchemaOptions`, `SchemaField`, `SchemaFieldType`, `SchemaReadResult`, `SchemaRowError`, `SchemaRowErrorReason`, `SheetImage`, `SheetState`, `SheetToCsvOptions`, `SheetToObjectsOptions`, `SheetView`, `SheetViewPart`, `StandardSchemaIssue`, `StandardSchemaResult`, `StandardSchemaV1`, `StreamingColumn`, `TableToSheetOptions`, `WorkbookMetadata` y `WriteColumn`.
