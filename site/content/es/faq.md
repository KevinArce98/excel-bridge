---
title: Preguntas frecuentes
description: Respuestas cortas a las preguntas más comunes sobre excel-bridge, cada una con un enlace a la página que la cubre.
group: Referencia
groupOrder: 3
order: 6
---

# Preguntas frecuentes

Respuestas cortas, cada una con un enlace a la página que tiene los detalles.

## ¿Por qué mi fecha está un día corrida?

Un `Date` se escribe como hora local de reloj, así que `new Date(2024, 0, 15)` es el 15 de enero en cualquier zona horaria. Una fecha a medianoche UTC como `new Date('2024-01-15')` es la noche del 14 de enero con desfases negativos, y ese es el día que muestra el archivo. Construye las fechas con el constructor local. Consulta [Escribe valores y fórmulas](../guide/values/#fechas).

## ¿Por qué `res.send` envía una lista de números?

Los escritores devuelven un `Uint8Array` simple, no un `Buffer`, y Express 4 envía un `Uint8Array` como JSON. Envuélvelo: `res.send(Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength))`, o conecta el escritor de streaming con `pipe`. Consulta [Exporta archivos grandes con streaming](../guide/streaming/#express-y-node-puro).

## ¿Puede conservar gráficos, imágenes o comentarios?

Sí. [`fillTemplate` y `patchWorkbook`](../guide/templates/) cambian valores de celda y copian todas las demás partes sin cambios. `Workbook` modela las imágenes ancladas a celdas, las notas (los comentarios clásicos de Excel), las tablas de Excel, la protección de hojas, la configuración de impresión y los nombres definidos. Con sus [partes opcionales](../guide/workbook/#partes-opcionales) también conserva los gráficos anclados a celdas, los comentarios encadenados, las tablas dinámicas sobre un rango del libro y las partes que no modela, como las formas, los minigráficos, las segmentaciones, el tema y las macros, y mueve aquello a lo que apuntan cuando insertas o eliminas filas y columnas. Vuelve a escribir los gráficos comunes a partir de sus opciones, lo que descarta formato como las fuentes y las líneas de tendencia, y copia los demás gráficos tal como estaban; consulta [Conserva gráficos en un Workbook](../guide/charts/#conserva-graficos-en-un-workbook). Descarta las hojas de gráfico, los controles de formulario y los objetos incrustados: consulta [Qué conserva un ciclo de ida y vuelta](../guide/workbook/#que-conserva-un-ciclo-de-ida-y-vuelta). Para crear imágenes, usa [`image()`](../guide/images/); para leerlas, [`readImages()`](../guide/images/#lee-imagenes); para gráficos, [`chart()` y `readCharts()`](../guide/charts/); para notas y tablas, [`note()` y `table()`](../guide/notes-tables/), y para tablas dinámicas y comentarios encadenados, [`pivotTable()` y `threadedComment()`](../guide/pivots-comments/). Consulta [Límites y alternativas](../limitations/).

## ¿Puedo rellenar una plantilla y conservar todo lo demás?

Sí, con [`fillTemplate`](../guide/templates/), que reemplaza los `{{marcadores}}` en el texto de las celdas, o con `patchWorkbook`, que define celdas por dirección. Ambos conservan gráficos, macros, nombres definidos, temas y todas las demás partes. Cambian valores de celda y, con `insertRows`, repiten una fila de plantilla una vez por elemento; `patchWorkbook` también inserta y elimina filas y columnas. No añaden estilos ni añaden, renombran o eliminan hojas. Para eso, carga el archivo con `Workbook`, que conserva lo que modela, conserva los gráficos, las tablas dinámicas, los comentarios encadenados y casi todas las demás partes cuando pasas sus [partes opcionales](../guide/workbook/#partes-opcionales), y [descarta el resto](../guide/workbook/#que-cambia-o-descarta).

## ¿Cuánto pesa?

Depende de lo que importes. `ExcelWriter` agrega 16.7 KB min+gzip a un paquete de navegador, `ExcelReader` 14.4 KB, `streamSheetRows` 11.3 KB, `createExcelWorkbookStream` 11.3 KB y todo junto 152.3 KB. No es el más pequeño en cada fila de la comparación. Consulta [Rendimiento y tamaño](../performance/).

## ¿Es el más rápido?

No. Escribir 50,000 filas × 10 columnas tomó unos 560 ms, frente a unos 390 ms de hucre y 1430 ms de ExcelJS en la misma máquina. Consulta [Rendimiento y tamaño](../performance/#velocidad-de-escritura).

## ¿Funciona en Bun, Deno y Cloudflare Workers?

El paquete empaquetado se somete a una prueba de humo en Node 22, Bun 1.x y Deno 2.x en CI. `xlsxResponse` está escrito para servidores de estilo fetch como Cloudflare Workers, Deno, Bun, los route handlers de Next.js y Hono, pero CI no se ejecuta en Workers. CI ejecuta una prueba de humo en Chromium sin interfaz; Firefox y Safari no se prueban. Consulta [dónde se ha probado](../limitations/#donde-se-ha-probado).

## `npm audit` marca `xlsx`. ¿Qué opciones tengo?

`xlsx@0.18.5`, la última versión de SheetJS en npm, tiene dos avisos de severidad alta: contaminación de prototipos al leer un archivo manipulado, corregida en la 0.19.3, y un ReDoS, corregido en la 0.20.2. Ninguna corrección está en npm. Puedes instalar la Community Edition de SheetJS desde su propio CDN, o pasar a excel-bridge con una equivalencia llamada por llamada. Consulta [Si `npm audit` marca `xlsx`](../migrate/sheetjs/#si-npm-audit-marca-xlsx).

## ¿Es seguro leer archivos de usuarios no confiables?

No por sí solo. El lector tiene [límites](../guide/errors/#limites-del-lector) que rechazan los archivos grandes, pero un archivo por debajo de todos los valores predeterminados aún puede usar gigabytes de memoria. Limita el tamaño de la carga, baja los límites y analiza en un worker o en un proceso separado que se pueda reiniciar. Consulta [Seguridad](../security/) y la [receta del Web Worker](../guide/recipes/#un-web-worker-para-cargas-no-confiables).

## ¿Puede el texto de un usuario convertirse en una fórmula?

No. Una cadena simple siempre es texto, aunque empiece con `=`. Solo `{ formula }` escribe una fórmula, así que nunca le pases entrada no confiable. Consulta [Escribe valores y fórmulas](../guide/values/#formulas).

## ¿Por qué mi fórmula aparece vacía en algunas aplicaciones?

La biblioteca nunca calcula fórmulas. El archivo le pide a Excel que recalcule al abrir, pero un lector que no calcula muestra solo el valor almacenado. Pasa `{ formula, result }` para almacenar uno. Consulta [Escribe valores y fórmulas](../guide/values/#formulas).

## ¿Lee o escribe CSV?

Sí. [`sheetToCsv`](../guide/import-export/) convierte una hoja leída en CSV RFC 4180, y `csvToRows` analiza CSV en filas que acepta el escritor. Las hojas de cálculo OpenDocument las leen y escriben [`parseOds` y `createOdsBuffer`](../guide/import-export/#lee-y-escribe-opendocument-ods). Los archivos `.xlsb` los leen y escriben [`parseXlsb` y `createXlsbBuffer`](../guide/reading/#lee-un-archivo-xlsb). Consulta [Límites y alternativas](../limitations/).

## ¿Puede leer un archivo .xls antiguo?

Sí. `parseXls` lee un `.xls` de Excel 97-2003 en el mismo `ParsedWorkbook` que `parseExcel`, con valores, fechas, formatos de número, rangos combinados y diseño, pero sin los demás estilos ni el texto de las fórmulas. No escribe `.xls`, y no lee archivos de Excel 5.0/95 ni archivos protegidos con contraseña. Consulta [Lee un archivo .xls antiguo](../guide/reading/#lee-un-archivo-xls-antiguo).

## ¿Puede leer y escribir archivos .xlsb?

Sí. `parseXlsb` lee un libro binario de Excel en el mismo `ParsedWorkbook` que `parseExcel`, con valores, fechas, formatos de número, rangos combinados y diseño, pero sin los demás estilos ni el texto de las fórmulas. `createXlsbBuffer` escribe las mismas hojas que `ExcelWriter`, con estilos de celda, pero guarda cada fórmula como su `result` en caché. Consulta [Lee un archivo .xlsb](../guide/reading/#lee-un-archivo-xlsb) y [Escribe un archivo .xlsb](../guide/import-export/#escribe-un-archivo-xlsb).

## ¿Puede leer un archivo enorme sin cargarlo completo?

Sí, los valores de una hoja. [`streamSheetRows`](../guide/reading/#lee-un-archivo-grande-fila-por-fila) la lee fila por fila desde bytes o un `Blob`, como `fs.openAsBlob(path)` en Node.js, y lee [los estilos y el diseño de las filas](../guide/reading/#estilos-y-diseno-de-las-filas) solo si lo pides. `ExcelReader` mantiene todo el archivo en memoria. Para escribir, el [escritor de streaming](../guide/streaming/) produce archivos de un millón de filas sin mantenerlos en memoria.

## ¿Por qué `error instanceof ExcelBridgeError` es falso?

Las compilaciones ESM y CommonJS son copias separadas de la clase, así que `instanceof` puede fallar entre ellas. Usa `isExcelBridgeError(error)` y ramifica según `error.code`. Consulta [Maneja errores y límites](../guide/errors/).

## ¿Por qué TypeScript rechaza mi objeto de estilo?

Sin una anotación, TypeScript amplía literales como `align: 'center'` a `string`. Anota la hoja como `ExcelData`. Consulta [Da estilo a las celdas](../guide/styling/).

## ¿Se ha probado el resultado en Excel?

Los archivos se escriben para Excel 2016 y posteriores, pero CI no los abre en Excel, LibreOffice ni Google Sheets. El lector se prueba con archivos escritos por ExcelJS, SheetJS y hucre, el lector de `.xls`, con archivos escritos por SheetJS, y el lector y el escritor de `.xlsb`, contra SheetJS en las dos direcciones. Consulta [Límites y alternativas](../limitations/#donde-se-ha-probado).
