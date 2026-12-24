---
title: Añade imágenes
description: Coloca imágenes PNG, JPEG y GIF en una hoja con image(), lee las imágenes de un archivo con readImages() y consérvalas en un viaje de ida y vuelta con Workbook.
group: Guía
groupOrder: 2
order: 4.5
---

# Añade imágenes

`image(bytes, range, options?)` prepara un PNG, JPEG o GIF para la lista `images` de una hoja. Lee el tipo y el tamaño de los bytes y lleva consigo el código de dibujo, unos 1.2 KB min+gzip sobre `ExcelWriter`, así que un paquete que no la importa queda más pequeño.

```ts title="logo.ts" run=false
import fs from 'node:fs';
import { ExcelWriter, image } from 'excel-bridge';

const logo = fs.readFileSync('logo.png');

const bytes = new ExcelWriter().createWorkbookBuffer([
  {
    data: [[], [], [], ['Quarterly report']],
    images: [
      image(logo, 'A1', { width: 160, height: 48, description: 'Company logo' }),
      image(fs.readFileSync('chart.png'), 'D2:H14'),
    ],
  },
]);
```

## Dónde va una imagen

- **Una celda, como `'A1'`:** la imagen empieza en la esquina superior izquierda de esa celda con su propio tamaño en píxeles, o con `width` y `height` cuando los pasas.
- **Un rango, como `'D2:H14'`:** la imagen se estira sobre el rango y se mueve con su celda superior izquierda.

`name` y `description` definen el nombre de la imagen y el texto alternativo que anuncian los lectores de pantalla.

## Lee imágenes

El lector devuelve las imágenes de cada hoja cuando pasas `images: readImages()`. `readImages()` lleva consigo el código que lee los dibujos, así que un paquete que solo lee celdas no lo incluye.

```ts title="read-images.ts"
import fs from 'node:fs';
import { ExcelReader, readImages } from 'excel-bridge';

const reader = new ExcelReader({ images: readImages() });
const { sheets } = reader.parseFromBuffer(fs.readFileSync('data.xlsx'));

for (const picture of sheets[0].images ?? []) {
  console.log(picture.range, picture.contentType, picture.data.length, picture.description);
}
```

`sheet.images` no existe en una hoja sin imágenes. Cada imagen es un `ParsedImage`:

| Campo | Valor |
| --- | --- |
| `data` | Los bytes de la imagen, tal como están guardados en el archivo. |
| `extension`, `contentType` | Por ejemplo `'png'` e `'image/png'`, según el nombre del archivo y `[Content_Types].xml`. Un archivo `.jpg` se lee como `'jpeg'`. También se devuelven formatos distintos de PNG, JPEG y GIF, como EMF. |
| `range` | Las celdas que cubre la imagen, como `'D2:H14'`, o una celda, como `'A1'`, en la forma que recibe `image()`. |
| `from`, `to` | Dónde empieza la imagen y, si está anclada a dos celdas, dónde termina: `{ col, row, colOffset, rowOffset }`, desde cero, con los desplazamientos en píxeles dentro de esa celda. |
| `width`, `height` | El tamaño en píxeles, cuando el archivo lo guarda. |
| `name`, `description` | El nombre de la imagen y su texto alternativo, cuando el archivo los tiene. |

Para escribir en un archivo nuevo una imagen que leíste, pásala a `image(picture.data, picture.range, { width, height, name, description })`. Esa función acepta PNG, JPEG y GIF, y coloca la imagen sobre celdas completas.

Solo se leen las imágenes ancladas a celdas. Se omiten las formas, las imágenes dentro de un grupo, las imágenes ancladas a una posición fija de la hoja y las imágenes vinculadas, cuyos bytes no están en el archivo. Los gráficos se leen con [`readCharts()`](../charts/#lee-graficos). Las partes de dibujo y de imagen cuentan para `maxPartBytes` y `maxTotalBytes`. [`streamSheetRows`](../reading/#lee-un-archivo-grande-fila-por-fila) no lee imágenes.

## Conserva imágenes en un Workbook

[`Workbook.fromBuffer`](../workbook/) y `fromFile` leen las imágenes de cada hoja, y `toBuffer` y `toBlob` las vuelven a escribir en su propio formato, en las mismas celdas y con los mismos desplazamientos, con su nombre y su texto alternativo. Una imagen se queda con su hoja cuando cambias el nombre de la hoja o editas celdas, y se va con ella cuando eliminas la hoja. `Workbook` no tiene métodos para añadir ni quitar imágenes.

## Lo que no hace

- `image()` acepta bytes `Uint8Array` o `ArrayBuffer` de PNG, JPEG o GIF; otros formatos lanzan un error.
- Un viaje de ida y vuelta con `Workbook` conserva las imágenes que devuelve el lector, como se explica arriba, y escribe cada una para que se mueva con sus celdas sin cambiar de tamaño. Cuando el dibujo de una hoja también contiene algo más que imágenes y gráficos anclados a celdas, como una forma, un grupo o una imagen vinculada, un `Workbook` cargado con [`unknownParts: workbookUnknownParts()`](../workbook/#partes-opcionales) conserva ese dibujo entero tal cual, y mueve sus anclajes cuando insertas o eliminas filas y columnas. Sin esa parte, se conservan las imágenes y se descarta el resto del dibujo. Consulta [Qué conserva un ciclo de ida y vuelta](../workbook/#que-conserva-un-ciclo-de-ida-y-vuelta).
- El [escritor de streaming](../streaming/) también acepta `images`. Los bytes de las imágenes se escriben antes de la primera fila, así que mantenlos en memoria hasta que termine el stream.
