---
title: Edita un libro
description: Crea un libro con Workbook, o carga uno, cambia celdas, estilos y diseño, y guárdalo de nuevo.
group: Guía
groupOrder: 2
order: 7
---

# Edita un libro

`Workbook` crea un libro, o carga uno, lo edita y lo guarda de nuevo, sin reconstruir a mano los datos de las hojas. Reconstruye el archivo a partir de lo que modela la biblioteca, así que sirve para archivos que escribió esta biblioteca y para archivos simples de otras herramientas.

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

Carga con `Workbook.fromBuffer(buffer)`, o con `await Workbook.fromFile(file)` en el navegador. Ambos aceptan los mismos [límites del lector](../errors/) que `ExcelReader`. Guarda con `toBuffer()` o `toBlob()`.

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
| Notas y tablas | `setNote`, `getNotes`, `removeNote`, `addTable`, `getTables`, `removeTable` |
| Protección | `setSheetProtection`/`getSheetProtection`, `setWorkbookProtection`/`getWorkbookProtection` (pasa `null` para quitarla) |
| Documento | `getMetadata`, `setMetadata`, `setDefinedName`, `getDefinedNames`, `removeDefinedName` |
| Salida | `toBuffer`, `toBlob` |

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
- Las imágenes y las notas se mueven con sus celdas. Una imagen que abarca las filas insertadas crece; una cuyas celdas se eliminan todas se quita, y una nota en una celda eliminada se quita.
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

`Workbook.fromBuffer` y `fromFile` restauran:

- los datos en su fila y columna, los estilos, las celdas combinadas, los paneles inmovilizados y los anchos de columna
- los bordes por lado, las alturas de fila, las filas ocultas y las columnas ocultas
- las validaciones de datos, las reglas de formato condicional, los rangos de autofiltro, los hipervínculos y la visibilidad de las hojas
- las fórmulas con sus resultados guardados y los siete valores de error clásicos
- los niveles de esquema, la vista de la hoja (color de pestaña, derecha a izquierda, líneas de cuadrícula, zoom), la configuración de página con área y títulos de impresión, y los nombres definidos
- las imágenes ancladas a celdas, en su propio formato, en las mismas celdas y con los mismos desplazamientos, con su nombre y su texto alternativo (consulta [Conserva imágenes en un Workbook](../images/#conserva-imagenes-en-un-workbook))
- los colores de tema e indexados, guardados como el color RGB que les corresponde
- el texto enriquecido, los bordes diagonales, las notas, las tablas de Excel con su fila de totales, y la protección de hojas y del libro con el hash de contraseña guardado

## Qué cambia o descarta

- Gráficos, comentarios encadenados, tablas dinámicas, temas y macros, y las imágenes que el lector omite: formas, imágenes dentro de un grupo, imágenes ancladas a una posición fija e imágenes vinculadas. Usa [plantillas](../templates/) para conservarlos.
- Los criterios de filtro y el estado de ordenación definidos en Excel. Las filas ocultas por un filtro siguen ocultas, y `removeAutoFilter` muestra las filas bajo el rango eliminado.
- Los vínculos que el escritor no acepta (todo excepto `http:`, `https:`, `mailto:` o una ubicación dentro del libro) y las validaciones de un tipo que el lector no conoce. `ExcelReader` sigue devolviendo los vínculos.
- Los mensajes de entrada y de error de la validación, el estilo de error (detener, advertencia, información) y los interruptores de "mostrar mensaje". Toda regla guardada se escribe para mostrar ambos mensajes y para rechazar las entradas incorrectas.
- El texto de error distinto de los siete errores clásicos, que se guarda como texto.
- Los formatos de número integrados, que se vuelven a escribir como códigos explícitos, en en-US para los formatos de fecha y hora que dependen de la configuración regional. La fecha corta integrada (id 14) sigue siendo la fecha corta.
- El vínculo entre un color y el tema. Un color de tema o indexado se guarda como RGB, así que cambiar el tema en Excel ya no lo cambia. Un color con `tint` puede diferir un poco de lo que mostraba Excel. Los colores automáticos, y los colores de tema en un archivo sin parte de tema, se descartan, y una línea de borde sin color pasa a ser negra.
- Los paneles divididos (se descartan).
- Las reglas de formato condicional distintas de `cellIs`, `expression`, `colorScale`, `dataBar` e `iconSet`, y las extensiones de Excel 2010 de las barras de datos y los conjuntos de iconos.
- El formato dentro de una nota, la posición de una nota cuando no está junto a su celda, una tabla de Excel sin fila de encabezado y el estilo personalizado de una tabla (recibe `TableStyleMedium2`).
- La altura de fila y el ancho de columna predeterminados.
- Una fórmula compartida, que se guarda como una fórmula normal por celda.
- La fórmula de un nombre definido se conserva como texto: renombrar una hoja actualiza el ámbito de sus nombres locales, pero no los nombres de hoja dentro de las fórmulas.
- Una fórmula almacenada cuyo texto empieza con `=`. Excel no escribe una, pero un archivo hecho por 1.x a partir de una cadena como `=== Summary ===` la tiene. `Workbook` la guarda sin ese primer `=`, y una fórmula que es solo `=` hace que `toBuffer` lance un error.

Una columna guardada con ancho 0 sigue teniendo ancho 0 cuando la muestras con `setColumnHidden`. Define también su ancho.

> [!LIMIT]
> Si necesitas editar un archivo y conservar todo lo que no tocaste, como una plantilla con gráficos o macros, `Workbook` no es la herramienta adecuada: reconstruye el archivo a partir de su modelo. `openXlsx` y `saveXlsx` de hucre conservan las partes que no modelan.
