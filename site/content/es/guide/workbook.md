---
title: Edita un libro
description: Crea un libro con Workbook, o carga uno, cambia celdas, estilos y diseño, y guárdalo de nuevo.
group: Guía
groupOrder: 2
order: 7
---

# Edita un libro

`Workbook` crea un libro, o carga uno, lo edita y lo guarda de nuevo, sin reconstruir a mano los datos de las hojas. Reconstruye las celdas, los estilos y el diseño a partir de lo que modela la biblioteca. Los gráficos, las tablas dinámicas, los comentarios encadenados, las opciones de Excel 2010 de las barras de datos y los conjuntos de iconos, y las partes de un archivo cargado que la biblioteca no modela, como las formas, los minigráficos, las segmentaciones, las macros y el tema, son [partes opcionales](#partes-opcionales) que pasas al cargar o crear el libro, así que un `Workbook` que no las necesita sigue siendo pequeño.

```ts title="workbook.ts"
import fs from 'node:fs';
import { Workbook } from 'excel-bridge';

const wb = Workbook.create();
wb.addSheet('Sales', [
  ['Product', 'Price', 'Qty'],
  ['Laptop', 999.99, 5],
]);
wb.setCellStyle('Sales', 0, 0, { bold: true, background: '#4472C4', color: '#FFFFFF' });
wb.setFreezePane('Sales', { row: 1 });
wb.setMetadata({ creator: 'My App', title: 'Sales Report' });
fs.writeFileSync('sales.xlsx', wb.toBuffer());

const existing = Workbook.fromBuffer(fs.readFileSync('sales.xlsx'));
existing.setCellValue('Sales', 1, 1, 899.99);
const blob = existing.toBlob();
```

Carga con `Workbook.fromBuffer(buffer)`, o con `await Workbook.fromFile(file)` en el navegador. Ambos aceptan los mismos [límites del lector](../errors/) que `ExcelReader` y las [partes opcionales](#partes-opcionales). Guarda con `toBuffer()` o `toBlob()`.

## Partes opcionales

Pasa una parte a `Workbook.fromBuffer`, `fromFile` o `Workbook.create` para conservar una función. Cada parte lleva el código de su función, así que un bundle que no importa su helper no crece.

| Clave | Helper | Qué conserva |
| --- | --- | --- |
| `charts` | `workbookCharts()` | Los gráficos anclados a celdas, que se vuelven a escribir con `chart()` o se copian tal como estaban (consulta [Conserva gráficos en un Workbook](../charts/#conserva-graficos-en-un-workbook)) |
| `pivotTables` | `workbookPivotTables()` | Las tablas dinámicas sobre un rango del libro, y `addPivotTable` (consulta [Consérvalos en un Workbook](../pivots-comments/#conservalos-en-un-workbook)) |
| `threadedComments` | `workbookThreadedComments()` | Los comentarios encadenados con sus respuestas, y `setThreadedComment` |
| `formatExtensions` | `workbookFormatExtensions()` | Las opciones de Excel 2010 de las barras de datos y los conjuntos de iconos, como la dirección de la barra, el eje y conjuntos de iconos como `3Stars` (consulta [Barras de datos y conjuntos de iconos de Excel 2010](../rules/#barras-de-datos-y-conjuntos-de-iconos-de-excel-2010)) |
| `unknownParts` | `workbookUnknownParts()` | Las partes que la biblioteca no modela, como las formas, los minigráficos, las segmentaciones, las macros y el tema (consulta [Qué conserva un ciclo de ida y vuelta](#que-conserva-un-ciclo-de-ida-y-vuelta)) |

```ts title="parts.ts"
import fs from 'node:fs';
import {
  Workbook,
  workbookCharts,
  workbookFormatExtensions,
  workbookPivotTables,
  workbookThreadedComments,
  workbookUnknownParts,
} from 'excel-bridge';

const everything = Workbook.fromBuffer(fs.readFileSync('sales.xlsx'), {
  charts: workbookCharts(),
  pivotTables: workbookPivotTables(),
  threadedComments: workbookThreadedComments(),
  formatExtensions: workbookFormatExtensions(),
  unknownParts: workbookUnknownParts(),
});
fs.writeFileSync('copy.xlsx', everything.toBuffer());

const report = Workbook.create({ threadedComments: workbookThreadedComments() });
report.addSheet('Sales', [['Region', 'Sales'], ['North', 120]]);
report.setThreadedComment('Sales', 'B2', { author: 'Ana', text: 'Revisa este total' });
```

Sin una parte, la carga descarta su función: un gráfico, una tabla dinámica o un comentario encadenado no se lee, una barra de datos o un conjunto de iconos se guarda sin sus opciones de Excel 2010, y un conjunto de iconos que solo conoce Excel 2010, como `3Stars`, se descarta. Las celdas de una tabla dinámica conservan sus valores. `addPivotTable` y `setThreadedComment` lanzan `INVALID_INPUT` sin su parte, con un mensaje que nombra el helper. `getPivotTables` y `getThreadedComments` devuelven `[]`, y `removePivotTable` y `removeThreadedComment` no hacen nada. Una barra de datos o un conjunto de iconos hecho con [`dataBar()` o `iconSet()`](../rules/#barras-de-datos-y-conjuntos-de-iconos-de-excel-2010) lleva consigo sus opciones de Excel 2010 y se escribe sin la parte.

## Métodos

Las filas y las columnas empiezan en cero, y las hojas se identifican por nombre.

| Área | Métodos |
| --- | --- |
| Hojas | `addSheet`, `renameSheet`, `removeSheet`, `getSheetNames`, `getSheetData`, `getSheetState`, `setSheetState` |
| Celdas | `getCellValue`, `setCellValue`, `getCellStyle`, `setCellStyle` |
| Filas y columnas | `insertRows`, `deleteRows`, `insertColumns`, `deleteColumns`, `duplicateRow` |
| Diseño | `setMergeCells`, `setFreezePane`, `setColumnWidths`, `setAutoWidth`, `setRowHeight`/`getRowHeight`, `setRowHidden`/`isRowHidden`, `setColumnHidden`/`isColumnHidden`, `setRowOutlineLevel`/`getRowOutlineLevel`, `setColumnOutlineLevel`/`getColumnOutlineLevel` |
| Vista e impresión | `setSheetView`/`getSheetView`, `setPageSetup`/`getPageSetup` |
| Reglas y vínculos | `addValidation`, `addConditionalFormat`, `setAutoFilter`, `getAutoFilter`, `removeAutoFilter`, `setHyperlink`, `getHyperlinks`, `removeHyperlink` |
| Notas y tablas | `setNote`, `getNotes`, `removeNote`, `addTable`, `getTables`, `removeTable`, `getTableStyles`, `setTableStyle`, `removeTableStyle` |
| Tablas dinámicas y comentarios encadenados | `addPivotTable`, `getPivotTables`, `removePivotTable`, `setThreadedComment`, `getThreadedComments`, `removeThreadedComment`, con sus [partes](#partes-opcionales) |
| Protección | `setSheetProtection`/`getSheetProtection`, `setWorkbookProtection`/`getWorkbookProtection` (pasa `null` para quitarla) |
| Documento | `getMetadata`, `setMetadata`, `setDefinedName`, `getDefinedNames`, `removeDefinedName` |
| Salida | `toBuffer`, `toBlob`, `hasMacros` |

## Inserta y elimina filas y columnas

`insertRows(sheet, index, count = 1)` inserta filas vacías antes de la fila `index`, y `deleteRows(sheet, index, count = 1)` elimina filas desde `index`. `insertColumns` y `deleteColumns` hacen lo mismo con columnas. `duplicateRow(sheet, index, count = 1)` inserta `count` copias de la fila `index` justo debajo de ella.

```ts title="rows.ts"
import { Workbook } from 'excel-bridge';

const wb = Workbook.create();
wb.addSheet('Sales', [
  ['Item', 'Qty'],
  ['Laptop', 2],
  ['Total', { formula: 'SUM(B2:B2)' }],
]);
wb.duplicateRow('Sales', 1, 2);
wb.setCellValue('Sales', 2, 0, 'Dock');
wb.setCellValue('Sales', 3, 0, 'Cable');
wb.insertRows('Sales', 0);
console.log(wb.getCellValue('Sales', 5, 1));
```

El ejemplo imprime `{ formula: 'SUM(B3:B5)' }`: las copias hicieron que el total abarcara las filas 2 a 4, y la fila insertada arriba bajó todo una posición.

El cambio mueve las celdas y los estilos y sigue las reglas de Excel para todo lo que apunta a ellos:

- Las fórmulas de todas las hojas que apuntan a la hoja editada se mueven con las celdas, tanto si sus partes son relativas como absolutas (`$`). Un rango que abarca las filas insertadas crece, y un rango que pierde filas se encoge.
- Una referencia a una celda eliminada, o a un rango cuyas filas se eliminan todas, pasa a ser `#REF!`.
- Los rangos combinados, las validaciones de datos, los formatos condicionales y sus fórmulas, los hipervínculos y sus ubicaciones dentro del libro, el autofiltro, los nombres definidos, el área de impresión y los títulos de impresión se mueven o cambian de tamaño del mismo modo. Los que pierden todas sus celdas se eliminan, y un rango combinado que queda con una sola celda se elimina.
- Las alturas de fila, las filas y columnas ocultas, los niveles de esquema y los anchos de columna se mueven con sus filas y columnas. Las filas y columnas insertadas están vacías y no tienen estilo.
- Las imágenes, los gráficos, las notas y los comentarios encadenados se mueven con sus celdas. Una imagen o un gráfico que abarca las filas insertadas crece; uno cuyas celdas se eliminan todas se quita, y una nota o un hilo en una celda eliminada se quita. Los rangos de las series de los gráficos que apuntan a la hoja editada se mueven como las fórmulas.
- El rango de origen de una tabla dinámica se mueve y cambia de tamaño como el rango de una fórmula, y su celda de destino se mueve. Una cuyo rango de origen completo o cuya celda de destino se elimina se quita.
- Una tabla de Excel crece cuando se insertan filas dentro de ella o cuando se duplica su última fila, se encoge cuando se eliminan filas de su cuerpo y se quita cuando se eliminan todas sus filas o columnas. Una edición que eliminaría su fila de encabezado o de totales, la dejaría sin filas de cuerpo, o insertaría o eliminaría columnas dentro de ella lanza `INVALID_INPUT` y no cambia nada: quita primero la tabla o edita alrededor de ella.
- El panel inmovilizado se queda donde está.

Una inserción que empujaría una celda con valor o con estilo más allá de la fila 1.048.576 o de la columna 16.384 lanza `INVALID_INPUT`, igual que Excel se niega a empujar datos fuera de la hoja. Un índice fuera de la hoja, o una cantidad menor que 1, también lanza `INVALID_INPUT`.

`duplicateRow` copia los valores, los estilos, la altura, el estado oculto y el nivel de esquema de la fila, y los rangos combinados y los hipervínculos que contiene. Una fórmula se mueve a su fila, como al rellenar hacia abajo: `B2*C2` pasa a ser `B3*C3`, y la copia no tiene `result` guardado. Un rango que abarca la fila copiada crece para abarcar las copias, como hizo `SUM(B2:B2)` arriba, y lo mismo las validaciones y los formatos condicionales de esa fila. Insertar en Excel no toca un rango que termina justo encima de las filas insertadas. Coincide con [`fillTemplate` con `insertRows`](../templates/#repite-una-fila-de-plantilla).

> [!NOTE]
> El `result` guardado de una fórmula no cambia cuando sus referencias se mueven. Las referencias a otros libros y las referencias 3D como `Jan:Dec!A1` no cambian.

## Qué obtienes de un archivo cargado

`getCellValue` y `getSheetData` devuelven los mismos valores que escribes. Una fórmula cargada vuelve como `{ formula, result? }` con el valor guardado en el archivo, un error cargado como `{ error }` y el texto enriquecido como `{ richText }`. El texto sigue siendo texto, incluso cuando empieza con `=`.

> [!WARNING]
> El `result` de una fórmula es el valor que guardó el archivo. No cambia cuando editas las celdas que usa la fórmula, así que puede quedar desactualizado hasta que Excel recalcule al abrir. Asigna a la celda `{ formula }` sin `result` para descartarlo.

`getSheetData(name)` tiene huecos donde el archivo tiene filas en blanco: `length` es la última fila más uno, `for...of` produce `undefined` en un hueco y `JSON.stringify` escribe `null`. Una hoja cargada cuyo nombre Excel rechazaría, por ejemplo uno de más de 31 caracteres, se carga, pero guardar lanza un error hasta que le des un nombre válido con `renameSheet`.

## Qué conserva un ciclo de ida y vuelta

`Workbook.fromBuffer` y `fromFile` restauran lo que modela la biblioteca:

- los datos en su fila y columna, los estilos, las celdas combinadas, los paneles inmovilizados y los anchos de columna
- los bordes por lado, las alturas de fila, las filas ocultas y las columnas ocultas
- las validaciones de datos, las reglas de formato condicional, los rangos de autofiltro, los hipervínculos y la visibilidad de las hojas
- las fórmulas con sus resultados guardados y los siete valores de error clásicos
- los niveles de esquema, la vista de la hoja (color de pestaña, derecha a izquierda, líneas de cuadrícula, zoom), la configuración de página con área y títulos de impresión, y los nombres definidos
- las imágenes ancladas a celdas, en su propio formato, en las mismas celdas y con los mismos desplazamientos, con su nombre y su texto alternativo (consulta [Conserva imágenes en un Workbook](../images/#conserva-imagenes-en-un-workbook))
- con `workbookCharts()`, los gráficos anclados a celdas: los de columnas, barras, líneas, áreas, circulares, de anillo y de dispersión se vuelven a escribir con `chart()`, y los demás se copian tal como estaban (consulta [Conserva gráficos en un Workbook](../charts/#conserva-graficos-en-un-workbook))
- los colores de tema e indexados, guardados como el color RGB que les corresponde
- el texto enriquecido, los bordes diagonales, las notas, las tablas de Excel con su fila de totales, sus fórmulas de totales, sus columnas calculadas y sus estilos propios, y la protección de hojas y del libro con el hash de contraseña guardado
- con `workbookFormatExtensions()`, las opciones de Excel 2010 de las barras de datos y los conjuntos de iconos
- con `workbookThreadedComments()`, los comentarios encadenados con sus respuestas, y con `workbookPivotTables()`, las tablas dinámicas cuyo origen es un rango del libro, que se vuelven a escribir desde los datos de origen al guardar (consulta [Consérvalos en un Workbook](../pivots-comments/#conservalos-en-un-workbook))

Con `workbookUnknownParts()`, también conservan las partes del archivo que la biblioteca no modela, y `toBuffer` y `toBlob` las vuelven a escribir:

- las formas, los cuadros de texto, los grupos y los conectores, con las imágenes y los gráficos de la misma hoja: se conserva tal como estaba el dibujo entero de una hoja cuando contiene algo más que imágenes y gráficos anclados a celdas, o un gráfico y no hay `workbookCharts()`, y entonces el modelo no escribe imágenes ni gráficos para esa hoja
- las tablas dinámicas que el modelo no puede reconstruir, o todas sin `workbookPivotTables()`, con sus cachés, y las segmentaciones y escalas de tiempo
- el tema, así que las fuentes del tema y los colores del tema de los gráficos, las formas y los estilos de tabla dinámica siguen vinculados a él
- las macros: el proyecto VBA, su firma y los nombres de código del libro y de sus hojas
- los minigráficos, las validaciones de datos de Excel 2010 y los formatos condicionales de Excel 2010 que el modelo no guarda, como las reglas que apuntan a otra hoja, o todas las reglas guardadas solo en la lista de extensiones de Excel 2010 sin `workbookFormatExtensions()`
- los vínculos externos, las conexiones de datos, las tablas de consulta, las partes XML personalizadas, las propiedades personalizadas del documento y las demás partes a las que apuntan el paquete o el libro

Una parte conservada se vuelve a escribir byte a byte, salvo que una edición cambie algo a lo que apunta. Sin `workbookUnknownParts()`, se descartan todas y solo se guarda lo que modela la biblioteca, como hacía `Workbook` antes de 3.0.

```ts title="keep-parts.ts"
import fs from 'node:fs';
import { Workbook, workbookUnknownParts } from 'excel-bridge';

const workbook = Workbook.fromBuffer(buffer, { unknownParts: workbookUnknownParts() });
workbook.insertRows('Sales', 1);
workbook.setCellValue('Sales', 1, 0, 'b');
fs.writeFileSync(workbook.hasMacros ? 'report.xlsm' : 'report.xlsx', workbook.toBuffer());

const modelOnly = Workbook.fromBuffer(buffer);
console.log(modelOnly.hasMacros);
```

### Macros

`hasMacros` es `true` cuando el archivo se cargó con `workbookUnknownParts()` y tiene un proyecto VBA. Entonces `toBuffer` escribe un paquete habilitado para macros y `toBlob` le da el tipo `application/vnd.ms-excel.sheet.macroEnabled.12`. Guárdalo con la extensión `.xlsm`: Excel no abre un paquete habilitado para macros con el nombre `.xlsx`. La biblioteca no lee, no ejecuta ni cambia las macros, y una hoja que las macros buscan por su nombre debe conservar ese nombre.

### Cómo cambian las ediciones las partes conservadas

- Insertar o eliminar filas y columnas mueve aquello a lo que apuntan las partes conservadas, con las reglas de las celdas: las series de los gráficos de los dibujos conservados y los orígenes de las tablas dinámicas conservadas, en todas las hojas, los anclajes de los dibujos conservados, la ubicación de las tablas dinámicas conservadas, los minigráficos y los rangos y fórmulas de las reglas de Excel 2010 conservadas. En un dibujo conservado, un objeto configurado en Excel para no moverse con las celdas se queda donde está, y uno configurado para moverse sin cambiar de tamaño conserva su tamaño.
- Un objeto cuyas celdas se eliminan todas, o que quedaría más allá de la última fila o columna, se elimina, con su gráfico. Un minigráfico o una regla de Excel 2010 cuyas celdas se eliminan todas se elimina.
- Una tabla dinámica conservada se elimina cuando una edición inserta o elimina filas o columnas dentro de ella, cuando se elimina su hoja o su hoja de origen, o cuando se eliminan todas sus filas de origen. Una caché de tabla dinámica se va con su última tabla dinámica. Excel muestra los valores en caché de una tabla dinámica hasta que se actualiza (Datos > Actualizar todo), salvo que el archivo pida actualizarla al abrirse.
- Las segmentaciones y las escalas de tiempo se conservan mientras se conservan todas las tablas dinámicas y tablas de Excel que filtran. Cuando se elimina una de ellas, o es una tabla dinámica que el modelo reconstruye, se eliminan todas las segmentaciones y escalas de tiempo del libro.
- `renameSheet` cambia el nombre de la hoja en las series de los gráficos, los orígenes de las tablas dinámicas y las reglas de Excel 2010. Un gráfico, minigráfico o regla que apunta a una hoja eliminada se elimina.
- La cadena de cálculo (`xl/calcChain.xml`) nunca se escribe; Excel la reconstruye.
- Una parte conservada cuyo nombre también usa el escritor, como `xl/drawings/drawing1.xml`, se renombra, y lo que apunta a ella la sigue.
- Las partes conservadas cuentan para `maxPartBytes` y `maxTotalBytes`. Si una de ellas no se puede leer, el ciclo de ida y vuelta las descarta todas, como sin `workbookUnknownParts()`.

## Qué cambia o descarta

- Las hojas de gráfico, que pasan a ser hojas de cálculo vacías, los controles de formulario y ActiveX, los objetos incrustados, la imagen de fondo de una hoja, las imágenes de encabezado y pie de página, y los metadatos de celda, como los datos de matrices dinámicas y de valores enriquecidos. Sin `workbookUnknownParts()`, también el tema, las macros, las tablas dinámicas que el escritor no puede reconstruir (sus celdas quedan como valores) y todo lo que hay en un dibujo aparte de las imágenes y los gráficos anclados a celdas. Usa [plantillas](../templates/) para conservarlos.
- El formato de un gráfico que se vuelve a escribir con `chart()` y que sus opciones no cubren, como las fuentes, los colores por punto, las líneas de tendencia y el estilo del gráfico. Un gráfico de un dibujo que se conserva entero conserva su formato.
- Los criterios de filtro y el estado de ordenación definidos en Excel. Las filas ocultas por un filtro siguen ocultas, y `removeAutoFilter` muestra las filas bajo el rango eliminado.
- Los vínculos que el escritor no acepta (todo excepto `http:`, `https:`, `mailto:` o una ubicación dentro del libro) y las validaciones de un tipo que el lector no conoce. `ExcelReader` sigue devolviendo los vínculos.
- Los mensajes de entrada y de error de la validación, el estilo de error (detener, advertencia, información) y los interruptores de "mostrar mensaje". Toda regla guardada se escribe para mostrar ambos mensajes y para rechazar las entradas incorrectas.
- El texto de error distinto de los siete errores clásicos, que se guarda como texto.
- Los formatos de número integrados, que se vuelven a escribir como códigos explícitos, en en-US para los formatos de fecha y hora que dependen de la configuración regional. La fecha corta integrada (id 14) sigue siendo la fecha corta.
- El vínculo entre el color de una celda y el tema. Un color de tema o indexado de una celda se guarda como RGB, así que cambiar el tema en Excel ya no lo cambia. Un color con `tint` puede diferir un poco de lo que mostraba Excel. Los colores automáticos, y los colores de tema en un archivo sin parte de tema, se descartan, y una línea de borde sin color pasa a ser negra.
- Los paneles divididos (se descartan).
- Las reglas de formato condicional distintas de `cellIs`, `expression`, `colorScale`, `dataBar` e `iconSet`. Las reglas guardadas solo en la lista de extensiones de Excel 2010 que el modelo no guarda, como las que apuntan a otra hoja, se conservan tal como estaban con `workbookUnknownParts()`.
- El formato dentro de una nota, la posición de una nota cuando no está junto a su celda, una tabla de Excel sin fila de encabezado y un estilo de tabla que el archivo nombra pero no define (la tabla queda sin estilo). Los estilos propios de tablas dinámicas se descartan.
- El diseño, las selecciones de los filtros, el orden y el formato de una tabla dinámica cuando el modelo la reconstruye: se guarda en forma compacta con todos los elementos visibles. Las menciones y los datos de cuenta de los comentarios encadenados.
- La altura de fila y el ancho de columna predeterminados.
- Una fórmula compartida, que se guarda como una fórmula normal por celda.
- La fórmula de un nombre definido se conserva como texto: renombrar una hoja actualiza el ámbito de sus nombres locales, pero no los nombres de hoja dentro de las fórmulas.
- Una fórmula almacenada cuyo texto empieza con `=`. Excel no escribe una, pero un archivo hecho por 1.x a partir de una cadena como `=== Summary ===` la tiene. `Workbook` la guarda sin ese primer `=`, y una fórmula que es solo `=` hace que `toBuffer` lance un error.

Una columna guardada con ancho 0 sigue teniendo ancho 0 cuando la muestras con `setColumnHidden`. Define también su ancho.

> [!LIMIT]
> `Workbook` reconstruye las hojas, los estilos y la parte del libro, así que una parte conservada se escribe tal como se guardó: no se actualizan los valores en caché de los gráficos ni de las tablas dinámicas que conserva tal como estaban. Para cambiar celdas y dejar intactos todos los demás bytes, usa [plantillas](../templates/).
