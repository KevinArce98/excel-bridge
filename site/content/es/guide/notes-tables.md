---
title: Notas, tablas y protección
description: Agrega notas a las celdas, tablas de Excel con fila de totales, protección de hojas y del libro, y modifica tú mismo las partes del paquete con transform.
group: Guía
groupOrder: 2
order: 4.7
---

# Notas, tablas y protección

`note()`, `table()`, `sheetProtection()` y `workbookProtection()` preparan una función para el escritor y llevan su código consigo, así que un bundle que no los importa queda igual de pequeño que antes. El lector devuelve cada una cuando pasas su helper de lectura, como muestra [Lee notas, tablas y protección](#lee-notas-tablas-y-proteccion), y un ciclo de ida y vuelta con [`Workbook`](../workbook/) las conserva.

```ts title="report.ts"
import { ExcelWriter, note, sheetProtection, table, workbookProtection } from 'excel-bridge';
import type { ExcelData } from 'excel-bridge';

const sales: ExcelData = {
  data: [
    ['Region', 'Units', 'Revenue'],
    ['North', 120, 15000],
    ['South', 80, 9100],
    [],
  ],
  styles: { '1-1': { locked: false }, '2-1': { locked: false } },
  notes: [note('C1', 'Revenue in EUR, before tax', { author: 'Finance' })],
  tables: [
    table('A1:C4', {
      name: 'Sales',
      style: 'TableStyleMedium9',
      totalsRow: { Region: { label: 'Total' }, Units: 'sum', Revenue: 'sum' },
    }),
  ],
  options: { name: 'Sales', protection: sheetProtection({ password: 'review' }) },
};

const bytes = new ExcelWriter({
  protection: workbookProtection({ lockStructure: true }),
}).createWorkbookBuffer([sales]);
```

## Agrega notas

`note(cell, text, options?)` pone una nota en una celda para la lista `notes` de una hoja. Excel la muestra cuando el puntero pasa sobre la celda, o siempre con `visible: true`. Son las notas clásicas, que se llamaban comentarios antes de Excel 365; para los comentarios encadenados de Excel 365, con respuestas, consulta [Agrega comentarios encadenados](../pivots-comments/#agrega-comentarios-encadenados).

| Opción | Valor | Efecto |
| --- | --- | --- |
| `author` | `string` | El autor que Excel muestra en la barra de estado. |
| `width`, `height` | píxeles, de 1 a 4000 | El tamaño del cuadro. Predeterminado: 144 × 79, el de Excel. |
| `visible` | `boolean` | Muestra la nota sin pasar el puntero. |

- **El texto** es simple, conserva los saltos de línea y se escribe en Tahoma de 9 pt.
- **El tamaño** se mide con el ancho de columna y el alto de fila predeterminados de Excel, así que el cuadro sale más grande o más pequeño en una hoja con otros anchos.
- **Errores:** un rango en lugar de una celda, una segunda nota en la misma celda, un texto de más de 32,767 caracteres o un tamaño fuera de 1 a 4000 lanza un error.
- **Lectura:** con `notes: readNotes()`, `sheet.notes` lista `{ cell, text, author?, width?, height?, visible? }`. El formato dentro de una nota hecha en Excel, como su línea de autor en negrita, se lee como texto simple.

## Agrega tablas de Excel

`table(range, options)` convierte un rango en una tabla de Excel para la lista `tables` de una hoja. La primera fila del rango es el encabezado, y los nombres de las columnas son el texto de sus celdas.

| Opción | Valor | Efecto |
| --- | --- | --- |
| `name` | `string` | Obligatorio. Único en el libro. Letras, dígitos, `_` y `.`, empieza con una letra o `_`, y no puede parecer una referencia de celda como `A1`. |
| `style` | `TableStyleLight1`–`21`, `TableStyleMedium1`–`28`, `TableStyleDark1`–`11`, `'none'` o el nombre de un [estilo propio](#estilos-de-tabla-propios) | Predeterminado: `TableStyleMedium2`. `'none'` deja la tabla sin estilo. |
| `showRowStripes` | `boolean` | Predeterminado: `true`. |
| `showColumnStripes`, `showFirstColumn`, `showLastColumn` | `boolean` | Predeterminado: `false`. |
| `totalsRow` | `{ [columna]: función \| { label } \| { formula } }` | Convierte la última fila del rango en una fila de totales. |
| `calculatedColumns` | `{ [columna]: fórmula }` | Convierte una columna en calculada: cada celda del cuerpo recibe la fórmula. Ver [Fórmulas de totales y columnas calculadas](#formulas-de-totales-y-columnas-calculadas). |

Las funciones de totales son `sum`, `average`, `count`, `countNums`, `max`, `min`, `stdDev` y `var`. Cuando la celda de la fila de totales está vacía, el escritor la rellena con la fórmula `SUBTOTAL` correspondiente, como `SUBTOTAL(109,Sales[Revenue])`, o con la etiqueta. Un valor que pongas tú se conserva.

Un rango puede omitir su fila final, como en `table('A1:D', { name: 'Sales' })`. Entonces termina en la última fila de `data`, y con `totalsRow` la fila de totales se agrega debajo de esa fila. El [escritor de streaming](../streaming/#notas-tablas-y-reglas-en-un-stream) fija ese rango cuando ya se enviaron las filas. `Workbook.addTable` necesita un rango con fila final.

El escritor lanza un error, en lugar de dejar que Excel repare el archivo, cuando:

- una celda del encabezado está vacía, no es texto o repite otro encabezado (sin distinguir mayúsculas),
- el rango tiene menos de dos filas, o de tres con fila de totales,
- la tabla se superpone con otra tabla, con el `autoFilter` de la hoja o con celdas combinadas,
- dos tablas del libro comparten nombre, o `totalsRow` o `calculatedColumns` nombran una columna que el encabezado no tiene,
- `style` nombra un estilo que no es integrado ni está en `tableStyles` del escritor.

Con `tables: readTables()`, `sheet.tables` devuelve cada tabla como `{ range, name, style?, showRowStripes?, ..., totalsRow?, calculatedColumns? }`, sin los valores predeterminados. Una tabla sin estilo se lee como `style: 'none'`, y un estilo propio por su nombre. Una tabla sin fila de encabezado se omite.

### Fórmulas de totales y columnas calculadas

Una celda de la fila de totales acepta una fórmula propia con `{ formula }`, y `calculatedColumns` le da a una columna una sola fórmula para todas las filas, como Excel rellena una columna cuando escribes una fórmula en una tabla.

```ts title="table-formulas.ts"
import { ExcelWriter, table } from 'excel-bridge';

const bytes = new ExcelWriter().createWorkbookBuffer([
  {
    data: [
      ['Item', 'Price', 'Qty', 'Total'],
      ['Pen', 2, 30],
      ['Ink', 4, 12],
      [],
    ],
    tables: [
      table('A1:D4', {
        name: 'Orders',
        calculatedColumns: { Total: '[@Price]*[@Qty]' },
        totalsRow: { Item: { label: 'Total' }, Total: { formula: 'SUBTOTAL(109,[Total])*1.2' } },
      }),
    ],
  },
]);
```

- **Las referencias estructuradas** sin nombre de tabla, como `[Total]` o `[@Price]`, se escriben con el nombre de la tabla, `Orders[Total]`, y `@` se escribe como `[#This Row]`, la forma que Excel guarda en el archivo: `[@Price]` pasa a ser `Orders[[#This Row],[Price]]`. Una referencia que ya nombra una tabla, y el texto entre comillas, se conservan.
- **Celdas:** el escritor pone la fórmula en cada celda vacía del cuerpo de la columna y en la celda de totales vacía. Un valor que pongas tú se conserva, como Excel conserva una excepción en una columna calculada.
- **El archivo** guarda la fórmula dos veces, como la escribe Excel: en las celdas y en la parte de la tabla, como `calculatedColumnFormula` y como un total `custom` con `totalsRowFormula`. Excel recalcula las celdas al abrir.
- **La lectura** devuelve las fórmulas como las guarda el archivo, con el nombre de la tabla y `[#This Row]`. Un `Workbook` las conserva y mueve las referencias de celda que contienen cuando se mueven filas o columnas.

### Estilos de tabla propios

`tableStyle(name, elements)` define un estilo de tabla para la opción `tableStyles` del escritor. Una tabla lo usa por su nombre, como un estilo integrado, y Excel lo muestra en Personalizado en la galería de estilos de tabla.

```ts title="table-style.ts"
import { ExcelWriter, table, tableStyle } from 'excel-bridge';

const bytes = new ExcelWriter({
  tableStyles: [
    tableStyle('Marca', {
      wholeTable: { border: { top: 'thin', bottom: 'thin', horizontal: { style: 'thin', color: '#D9D9D9' } } },
      headerRow: { bold: true, color: '#FFFFFF', background: '#1F4E79' },
      totalRow: { bold: true, border: { top: 'double' } },
      firstRowStripe: { background: '#DDEBF7' },
    }),
  ],
}).createWorkbookBuffer([
  {
    data: [['Región', 'Unidades'], ['Norte', 120], ['Sur', 80], []],
    tables: [table('A1:B4', { name: 'Unidades', style: 'Marca', totalsRow: { Unidades: 'sum' } })],
  },
]);
```

- **Los elementos** son `wholeTable`, `headerRow`, `totalRow`, `firstColumn`, `lastColumn`, `firstRowStripe`, `secondRowStripe`, `firstColumnStripe`, `secondColumnStripe`, `firstHeaderCell`, `lastHeaderCell`, `firstTotalCell` y `lastTotalCell`, las partes que muestra el cuadro Modificar estilo de tabla de Excel.
- **Cada elemento** acepta los campos de estilo que Excel permite ahí: `background`, `color`, `bold`, `italic`, `underline`, `strike` y `border`. `border` es una línea para los cuatro lados exteriores, o una línea por lado, donde `horizontal` y `vertical` son las líneas entre las filas y columnas dentro del elemento. Las bandas tienen una fila o columna de ancho.
- **Los nombres** tienen de 1 a 255 caracteres, son únicos en el libro sin distinguir mayúsculas, y no son `'none'` ni un nombre integrado. `showRowStripes`, `showFirstColumn` y las demás opciones de la tabla activan y desactivan las bandas y columnas, igual que con un estilo integrado.
- **Errores:** un elemento o campo desconocido, un color o estilo de línea no válido, dos estilos con el mismo nombre, o una tabla cuyo `style` no es integrado ni está en `tableStyles` lanzan `INVALID_INPUT`.
- **Lectura:** con `tables: readTables()`, `parseExcel(bytes).tableStyles` lista `{ name, elements }` para cada estilo de tabla del archivo, con los colores del tema convertidos a RGB. Un `Workbook` los conserva, y `getTableStyles`, `setTableStyle` y `removeTableStyle` los cambian.

> [!NOTE]
> Una tabla ya tiene sus botones de filtro, así que el `autoFilter` de la hoja tiene que estar en otro lugar.

## Protege una hoja

`sheetProtection(options?)` va en `options.protection` de una hoja. Una hoja protegida rechaza cambios en las celdas bloqueadas. Todas las celdas están bloqueadas por defecto, así que da `locked: false` en su [estilo](../styling/) a las celdas donde la gente todavía puede escribir. `hidden: true` oculta la fórmula de una celda en la barra de fórmulas.

```ts title="protect.ts"
import { ExcelWriter, sheetProtection } from 'excel-bridge';

const bytes = new ExcelWriter().createWorkbookBuffer([
  {
    data: [
      ['Quantity', 3],
      ['Price', 9.5],
      ['Total', { formula: 'B1*B2' }],
    ],
    styles: { '0-1': { locked: false }, '2-1': { hidden: true } },
    options: {
      protection: sheetProtection({ password: 'review', formatColumns: true, sort: true }),
    },
  },
]);
```

Cada opción indica si la gente puede hacer algo mientras la hoja está protegida. Los valores predeterminados son los de Excel: seleccionar celdas está permitido y todo lo demás no.

| Opción | Predeterminado |
| --- | --- |
| `selectLockedCells`, `selectUnlockedCells` | `true` |
| `formatCells`, `formatColumns`, `formatRows` | `false` |
| `insertColumns`, `insertRows`, `insertHyperlinks` | `false` |
| `deleteColumns`, `deleteRows` | `false` |
| `sort`, `autoFilter`, `pivotTables` | `false` |
| `objects`, `scenarios` | `false` |

> [!WARNING]
> La protección de hojas y del libro no es cifrado. Cualquier programa puede leer el archivo, y la contraseña se guarda como un hash de 16 bits que cualquiera puede quitar editando el archivo. Úsala para evitar cambios por error, no para mantener datos en secreto.

- **`password`** acepta de 1 a 255 caracteres ASCII imprimibles y se guarda con el hash heredado de Excel: empezando en 0, para cada carácter del último al primero, rota el valor de 15 bits un bit a la izquierda y aplica XOR con el código del carácter; rota una vez más, aplica XOR con la longitud y XOR con `0xCE4B`. El resultado se escribe como cuatro dígitos hexadecimales, el mismo valor que escribe openpyxl para la misma contraseña.
- **`passwordHash`** acepta un hash ya guardado: cuatro dígitos hexadecimales, o el `{ algorithmName, hashValue, saltValue, spinCount }` que escribe Excel. Así un archivo cargado conserva su contraseña en un ciclo de ida y vuelta con `Workbook` sin que nadie la conozca.
- **Lectura:** con `protection: readProtection()`, `sheet.protection` contiene `passwordHash` y las opciones que difieren de los valores predeterminados. La contraseña en claro nunca se guarda.
- El [escritor de streaming](../streaming/) también acepta `protection` en una hoja.

## Protege la estructura del libro

`workbookProtection(options?)` va en la opción `protection` del escritor. Con `lockStructure`, activado por defecto, nadie puede agregar, eliminar, renombrar, mover ni mostrar hojas sin la contraseña. `lockWindows` bloquea además la disposición de las ventanas, algo que solo respetan algunas versiones de Excel. `password` y `passwordHash` funcionan igual que en una hoja, y `parseExcel(bytes, { protection: readProtection() }).protection` lo devuelve.

## Lee notas, tablas y protección

El lector omite las notas, las tablas y la protección a menos que las pidas, así `ExcelReader` sigue siendo pequeño. Pasa `readNotes()`, `readTables()` y `readProtection()`, cada uno en su propia opción, y el bundle incluye solo las partes que pases. `Workbook` siempre lee las tres.

```ts title="read-notes-tables.ts"
import {
  ExcelWriter,
  note,
  parseExcel,
  readNotes,
  readProtection,
  readTables,
  sheetProtection,
  table,
} from 'excel-bridge';

const bytes = new ExcelWriter().createWorkbookBuffer([
  {
    data: [
      ['Item', 'Qty'],
      ['Laptop', 2],
    ],
    notes: [note('A1', 'Product name')],
    tables: [table('A1:B2', { name: 'Items' })],
    options: { name: 'Stock', protection: sheetProtection() },
  },
]);

const sheet = parseExcel(bytes, {
  notes: readNotes(),
  tables: readTables(),
  protection: readProtection(),
}).sheets[0];
console.log(sheet.notes, sheet.tables, sheet.protection);
```

Sin un helper, el lector ni siquiera descomprime las partes que necesitaría: los comentarios y dibujos de las notas, y las partes de tabla de las tablas.

## Cambia el paquete antes de comprimirlo

`transform`, en las opciones del escritor, recibe todas las partes del paquete como un `Map` de ruta a texto o bytes, después de que el escritor las arma y antes de comprimirlas. Cambia, agrega o elimina partes ahí para usar una función que la biblioteca no modela. Este ejemplo fija un alto de fila predeterminado, que el escritor no escribe, en una hoja sin anchos de columna:

```ts title="transform.ts"
import { ExcelWriter } from 'excel-bridge';

const bytes = new ExcelWriter({
  transform: parts => {
    const sheet = parts.get('xl/worksheets/sheet1.xml');
    if (typeof sheet === 'string') {
      parts.set(
        'xl/worksheets/sheet1.xml',
        sheet.replace('<sheetData>', '<sheetFormatPr defaultRowHeight="24" customHeight="1"/><sheetData>')
      );
    }
  },
}).createWorkbookBuffer([{ data: [['Hello']] }]);
```

- Una parte tiene que seguir siendo un string o un `Uint8Array`; cualquier otra cosa lanza un error.
- Nada revisa lo que cambias: mantén el XML válido, y agrega un tipo de contenido y una relación para una parte nueva que Excel deba cargar.
- `Workbook.toBuffer(options)` y `toBlob(options)` pasan `transform` al escritor. El escritor de streaming no lo llama.
