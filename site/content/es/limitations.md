---
title: Límites y alternativas
description: Lo que excel-bridge no hace, los casos que lee mal, dónde se ha probado y cuándo conviene otra biblioteca.
group: Referencia
groupOrder: 3
order: 3
---

# Límites y alternativas

excel-bridge escribe informes y los lee de vuelta. No lo cubre todo, y esta página dice dónde se detiene.

## Cuándo conviene otra biblioteca

- **Crear gráficos, tablas dinámicas o comentarios encadenados.** El escritor y `Workbook` no los soportan. Para conservar los que ya tiene una plantilla, mira el punto siguiente. Las imágenes se escriben con [`image()`](../guide/images/), se leen con `readImages()` y `Workbook` las conserva, pero solo las ancladas a celdas. Las notas, las tablas de Excel, el texto enriquecido, los bordes diagonales y la protección de hojas sí están soportados: consulta [Notas, tablas y protección](../guide/notes-tables/) y [Da estilo a las celdas](../guide/styling/).
- **Editar un archivo más allá de los valores de celda y conservar todo lo que no tocaste.** `Workbook` reconstruye el archivo a partir de lo que modela, así que todo lo demás se descarta. [`fillTemplate` y `patchWorkbook`](../guide/templates/) conservan todas las demás partes, incluidos gráficos, imágenes, tablas dinámicas y macros. Cambian valores de celda y pueden [repetir una fila de plantilla](../guide/templates/#repite-una-fila-de-plantilla), pero no añaden estilos, no eliminan filas ni columnas y no editan hojas. `openXlsx` y `saveXlsx` de hucre conservan las partes que no modelan.
- **Leer un archivo muy grande con sus estilos.** [`streamSheetRows`](../guide/reading/#lee-un-archivo-grande-fila-por-fila) lee valores fila por fila desde bytes, un `Blob` o un stream de una sola pasada, pero no lee estilos, diseño ni imágenes. Desde un stream de una sola pasada guarda una hoja comprimida en memoria cuando la hoja llega antes que las partes que necesita, y todas las hojas cuando todas llegan antes que `xl/workbook.xml`.
- **ODS, `.xlsb`, escribir `.xls`, o los estilos y las fórmulas de un `.xls`.** Usa hucre o SheetJS. [`parseXls`](../guide/reading/#lee-un-archivo-xls-antiguo) lee los valores y el diseño de un `.xls` de Excel 97-2003, pero no los de Excel 5.0/95 ni los archivos protegidos con contraseña. El CSV lo cubren [`sheetToCsv` y `csvToRows`](../guide/import-export/).

## Dónde se ha probado

| Entorno | Soporte |
| --- | --- |
| Node.js | `^20.19.0`, `^22.13.0` o `>=24`, igual que `engines`. La suite de pruebas se ejecuta en las versiones mínimas admitidas, 20.19.0 y 22.13.0, y en la última versión de Node 20, 22 y 24. |
| Navegadores | CI ejecuta una prueba básica en Chromium sin interfaz: escribe con `ExcelWriter`, lee con `parseExcel` y `ExcelReader.parseFromFile`, hace un ciclo de ida y vuelta de un `Workbook` a través de un `Blob` y descarga un archivo con `downloadXlsx`. Firefox y Safari no se prueban. El código apunta a ES2022 y necesita `File` y `Blob`. |
| Formatos de módulo | ESM (`import`) y CommonJS (`require`). |
| Bun y Deno | El paquete empaquetado se somete a una prueba de humo en Node 22, Bun 1.x y Deno 2.x en CI. |
| Excel | Escrito para Excel 2016 y posteriores, pero CI no abre el resultado en Excel ni en Google Sheets. El lector se prueba con archivos escritos por ExcelJS, SheetJS y hucre. El lector de `.xls` se prueba con archivos escritos por SheetJS 0.20.3 y con registros BIFF8 que construyen las pruebas, no con archivos guardados por Excel. |
| LibreOffice | CI convierte con LibreOffice Calc a CSV y a `.xlsx` un libro con estilos, bordes, celdas combinadas, validación, formatos condicionales, hipervínculos, paneles inmovilizados y fórmulas, comprueba los valores del CSV y vuelve a leer el `.xlsx` guardado. |

## Escritura

- **Las fórmulas se recalculan al abrir.** El libro le pide a Excel que recalcule todas las fórmulas al cargarlo. Una fórmula sin `result` no lleva ningún valor almacenado, así que un lector que no calcula la muestra vacía: SheetJS con las opciones predeterminadas omite la celda, y openpyxl con `data_only` devuelve `None`.
- **Las fechas son valores de hora local de reloj.** `new Date(2024, 0, 15)` se escribe como el 15 de enero en cualquier zona horaria, con el formato de fecha corta integrado, a menos que el estilo de la celda tenga un `numberFormat` de fecha. Una fecha a medianoche UTC cae en el día anterior con desfases negativos, y una hora local dentro de un salto por horario de verano se adelanta.
- **Los bordes cubren los cuatro lados y la diagonal**, con 13 estilos de línea y colores RGB. No hay bordes en los formatos condicionales.
- **Las barras de datos y los conjuntos de iconos** se escriben en el formato de Excel 2007, sin las extensiones de Excel 2010: sin eje para valores negativos, sin relleno sólido y sin los conjuntos de iconos más nuevos, como `3Stars`.
- **Las notas** son texto simple, con un tamaño medido según el ancho de columna y el alto de fila predeterminados. Los comentarios encadenados no se escriben.
- **Las tablas de Excel** necesitan una fila de encabezado con texto, y su fila de totales usa solo las funciones integradas; no se escribe una fórmula de totales personalizada ni un estilo de tabla propio.
- **La protección de hojas y del libro no es cifrado.** Una contraseña en claro se guarda con el hash heredado de 16 bits de Excel, y solo se aceptan contraseñas en ASCII imprimible. Cualquiera puede quitar la protección editando el archivo.
- **`transform`** modifica las partes sin revisarlas, y el escritor de streaming no lo llama.
- **Valores predeterminados de diseño.** Una fila sin altura usa el valor predeterminado de Excel. La altura de fila y el ancho de columna predeterminados no se escriben ni se conservan; los niveles de esquema sí.
- **Solo rangos de AutoFilter.** Los criterios de filtro y el estado de ordenación no se escriben ni se leen.
- **Esquemas de hipervínculo.** El escritor acepta `http:`, `https:`, `mailto:` y ubicaciones dentro del libro.
- **El escritor de streaming** no admite `validations`, `conditionalFormats`, `notes`, `tables`, `sharedStrings`, `transform` ni un `state` de hoja, y siempre escribe las cadenas en línea. Su `autoWidth` mide solo las primeras `autoWidthRows` filas.

## Lectura

El lector no está reforzado para archivos no confiables más allá de sus [límites](../guide/errors/). `ExcelReader` mantiene todo el archivo en memoria. [`streamSheetRows`](../guide/reading/#lee-un-archivo-grande-fila-por-fila) mantiene las cadenas compartidas y una fila, más la hoja comprimida cuando un stream de una sola pasada envía la hoja antes que las partes que necesita.

Un seguidor de fórmula compartida se lee con la fórmula de la maestra trasladada a su propia celda, como la muestra Excel. Las imágenes solo se leen cuando pasas `images: readImages()`, y solo las ancladas a celdas. Los gráficos y los comentarios encadenados no se leen. Una tabla sin fila de encabezado se omite, y el formato dentro de una nota se lee como texto simple. Un color con `tint` se calcula con la fórmula que da el formato de archivo. No se ha comparado con el propio Excel, así que puede diferir un poco de lo que muestra Excel. Los archivos ZIP64 (de más de 4 GB) solo se leen desde un stream de una sola pasada.

[`parseXls`](../guide/reading/#lee-un-archivo-xls-antiguo) lee un `.xls` de Excel 97-2003 (BIFF8): valores de celda, fechas en los dos sistemas de fechas, formatos de número, rangos combinados, hojas ocultas, ancho de columnas, alto de filas, filas y columnas ocultas, niveles de esquema y paneles inmovilizados. Las fórmulas se leen como su valor en caché, sin el texto de la fórmula. Los demás estilos, la validación de datos, los formatos condicionales, los hipervínculos, los nombres definidos, los comentarios, las imágenes y las propiedades del documento no se leen; las hojas de gráfico y de macros se omiten; y una celda en blanco que solo tiene formato no aparece. Los archivos de Excel 5.0/95 (BIFF5), de Excel 2.x a 4.x y los protegidos con contraseña no se leen. Cada cadena de sectores y cada registro se comprueban contra el archivo y los límites del lector, y las pruebas corrompen archivos válidos para comprobar que solo se lanza un `ExcelBridgeError`.

Los formatos de número integrados se leen como códigos de formato, así que una celda con el formato de porcentaje de Excel se lee con `numberFormat: '0.00%'`. `formatCellValue` genera el texto que muestra Excel para un formato, pero no conoce el ancho de la columna: `General` conserva hasta 11 caracteres, se descartan los caracteres de relleno `*` y los formatos de fecha del sistema (`[$-F800]`, `[$-F400]`) muestran el patrón escrito.

## La capa de compatibilidad con SheetJS

`excel-bridge/sheetjs` cubre la API de la Community Edition de SheetJS solo para `.xlsx` y CSV. No lee archivos `.xls` antiguos (lanzan `UNSUPPORTED`), ODS, `.xlsb` ni HTML, y no tiene `XLSX.stream`, estilos de celda (`.s`), comentarios, hojas densas ni fórmulas de matriz. La lista completa, con los detalles de lectura y escritura que difieren de SheetJS, está en [Lo que no cubre la capa de compatibilidad](../migrate/sheetjs/#lo-que-no-cubre-la-capa-de-compatibilidad).

## Lo que no afirma

- No es el más pequeño en cada fila de la comparación. Consulta [Rendimiento y tamaño](../performance/).
- No es el más rápido: hucre escribe la carga de trabajo del benchmark más rápido (unos 390 ms frente a 560 ms).
- Nada de lo que se dice aquí afirma que un archivo se haya probado en Excel o Google Sheets, porque CI no abre ninguno allí. LibreOffice es la única aplicación en la que CI abre archivos.
