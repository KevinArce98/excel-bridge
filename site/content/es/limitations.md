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

- **Crear gráficos, comentarios, tablas de Excel, tablas dinámicas, texto enriquecido, bordes diagonales.** El escritor y `Workbook` no los soportan. ExcelJS y hucre cubren muchos de ellos. Para conservar los que ya tiene una plantilla, mira el punto siguiente. Las imágenes se escriben con [`image()`](../guide/images/) pero no se leen.
- **Editar un archivo más allá de los valores de celda y conservar todo lo que no tocaste.** `Workbook` reconstruye el archivo a partir de lo que modela, así que todo lo demás se descarta. [`fillTemplate` y `patchWorkbook`](../guide/templates/) conservan todas las demás partes, incluidos gráficos, imágenes, tablas dinámicas y macros, pero solo cambian valores de celda: no insertan filas, no añaden estilos ni editan hojas. `openXlsx` y `saveXlsx` de hucre conservan las partes que no modelan.
- **Leer un archivo muy grande desde un stream de una sola pasada, o con sus estilos.** [`streamSheetRows`](../guide/reading/#lee-un-archivo-grande-fila-por-fila) lee valores fila por fila desde bytes o un `Blob`, pero no desde un `ReadableStream` de una sola pasada, y no lee estilos ni diseño.
- **ODS o los antiguos `.xls` y `.xlsb`.** Usa hucre o SheetJS. El CSV lo cubren [`sheetToCsv` y `csvToRows`](../guide/import-export/).

## Dónde se ha probado

| Entorno | Soporte |
| --- | --- |
| Node.js | `^20.19.0`, `^22.13.0` o `>=24`, igual que `engines`. La suite de pruebas se ejecuta en las versiones mínimas admitidas, 20.19.0 y 22.13.0, y en la última versión de Node 20, 22 y 24. |
| Navegadores | CI ejecuta una prueba básica en Chromium sin interfaz: escribe con `ExcelWriter`, lee con `parseExcel` y `ExcelReader.parseFromFile`, hace un ciclo de ida y vuelta de un `Workbook` a través de un `Blob` y descarga un archivo con `downloadXlsx`. Firefox y Safari no se prueban. El código apunta a ES2022 y necesita `File` y `Blob`. |
| Formatos de módulo | ESM (`import`) y CommonJS (`require`). |
| Bun y Deno | El paquete empaquetado se somete a una prueba de humo en Node 22, Bun 1.x y Deno 2.x en CI. |
| Excel | Escrito para Excel 2016 y posteriores, pero CI no abre el resultado en Excel ni en Google Sheets. El lector se prueba con archivos escritos por ExcelJS, SheetJS y hucre. |
| LibreOffice | CI convierte con LibreOffice Calc a CSV y a `.xlsx` un libro con estilos, bordes, celdas combinadas, validación, formatos condicionales, hipervínculos, paneles inmovilizados y fórmulas, comprueba los valores del CSV y vuelve a leer el `.xlsx` guardado. |

## Escritura

- **Las fórmulas se recalculan al abrir.** El libro le pide a Excel que recalcule todas las fórmulas al cargarlo. Una fórmula sin `result` no lleva ningún valor almacenado, así que un lector que no calcula la muestra vacía: SheetJS con las opciones predeterminadas omite la celda, y openpyxl con `data_only` devuelve `None`.
- **Las fechas son valores de hora local de reloj.** `new Date(2024, 0, 15)` se escribe como el 15 de enero en cualquier zona horaria, con el formato de fecha corta integrado, a menos que el estilo de la celda tenga un `numberFormat` de fecha. Una fecha a medianoche UTC cae en el día anterior con desfases negativos, y una hora local dentro de un salto por horario de verano se adelanta.
- **Los bordes cubren los cuatro lados**, con 13 estilos de línea y colores RGB. No hay bordes diagonales ni bordes en los formatos condicionales.
- **Valores predeterminados de diseño.** Una fila sin altura usa el valor predeterminado de Excel. La altura de fila y el ancho de columna predeterminados no se escriben ni se conservan; los niveles de esquema sí.
- **Solo rangos de AutoFilter.** Los criterios de filtro y el estado de ordenación no se escriben ni se leen.
- **Esquemas de hipervínculo.** El escritor acepta `http:`, `https:`, `mailto:` y ubicaciones dentro del libro.
- **El escritor de streaming** no admite `validations`, `conditionalFormats`, `sharedStrings` ni un `state` de hoja, y siempre escribe las cadenas en línea. Su `autoWidth` mide solo las primeras `autoWidthRows` filas.

## Lectura

El lector no está reforzado para archivos no confiables más allá de sus [límites](../guide/errors/). `ExcelReader` mantiene todo el archivo en memoria. [`streamSheetRows`](../guide/reading/#lee-un-archivo-grande-fila-por-fila) mantiene las cadenas compartidas y una fila.

Un seguidor de fórmula compartida se lee con la fórmula de la maestra trasladada a su propia celda, como la muestra Excel. Las imágenes no se leen.

## Lo que no afirma

- No es el más pequeño en cada fila de la comparación. Consulta [Rendimiento y tamaño](../performance/).
- No es el más rápido: hucre escribe la carga de trabajo del benchmark más rápido (unos 390 ms frente a 560 ms).
- Nada de lo que se dice aquí afirma que un archivo se haya probado en Excel o Google Sheets, porque CI no abre ninguno allí. LibreOffice es la única aplicación en la que CI abre archivos.
