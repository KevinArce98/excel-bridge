---
title: Añade imágenes
description: Coloca imágenes PNG, JPEG y GIF en una hoja con image(), ancladas a una celda o estiradas sobre un rango.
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

## Lo que no hace

- `image()` acepta bytes `Uint8Array` o `ArrayBuffer` de PNG, JPEG o GIF; otros formatos lanzan un error.
- El lector no devuelve imágenes, y un viaje de ida y vuelta con [`Workbook`](../workbook/) las descarta. Para conservar las imágenes de un archivo existente, edítalo con una [plantilla](../templates/).
- El [escritor de streaming](../streaming/) también acepta `images`. Los bytes de las imágenes se escriben antes de la primera fila, así que mantenlos en memoria hasta que termine el stream.
