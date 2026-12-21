---
title: Add images
description: Place PNG, JPEG and GIF images on a sheet with image(), read the pictures of a file with readImages(), and keep them through a Workbook round trip.
group: Guide
groupOrder: 2
order: 4.5
---

# Add images

`image(bytes, range, options?)` prepares a PNG, JPEG or GIF for a sheet's `images` list. It reads the type and the size from the bytes and carries the drawing code with it, about 1.2 KB min+gzip on top of `ExcelWriter`, so a bundle that does not import it stays smaller.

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

## Where an image goes

- **One cell, such as `'A1'`:** the image starts at that cell's top-left corner at its own size in pixels, or at `width` and `height` when you pass them.
- **A range, such as `'D2:H14'`:** the image is stretched over the range and moves with its top-left cell.

`name` and `description` set the picture name and the alternative text that screen readers announce.

## Read images

The reader returns the pictures of each sheet when you pass `images: readImages()`. `readImages()` carries the code that reads drawings, so a bundle that reads only cells does not include it.

```ts title="read-images.ts"
import fs from 'node:fs';
import { ExcelReader, readImages } from 'excel-bridge';

const reader = new ExcelReader({ images: readImages() });
const { sheets } = reader.parseFromBuffer(fs.readFileSync('data.xlsx'));

for (const picture of sheets[0].images ?? []) {
  console.log(picture.range, picture.contentType, picture.data.length, picture.description);
}
```

`sheet.images` is missing for a sheet without pictures. Each picture is a `ParsedImage`:

| Field | Value |
| --- | --- |
| `data` | The image bytes, as stored in the file. |
| `extension`, `contentType` | Such as `'png'` and `'image/png'`, from the file name and `[Content_Types].xml`. A `.jpg` file reads as `'jpeg'`. Formats other than PNG, JPEG and GIF, such as EMF, are returned too. |
| `range` | The cells the picture covers, such as `'D2:H14'`, or one cell, such as `'A1'`, in the form `image()` takes. |
| `from`, `to` | Where the picture starts and, for a picture anchored to two cells, where it ends: `{ col, row, colOffset, rowOffset }`, zero-based, with the offsets in pixels inside that cell. |
| `width`, `height` | The size in pixels, when the file stores it. |
| `name`, `description` | The picture name and its alternative text, when the file has them. |

To write a picture you read into a new file, pass it to `image(picture.data, picture.range, { width, height, name, description })`. That accepts PNG, JPEG and GIF, and places the picture on whole cells.

Only pictures anchored to cells are read. Shapes, pictures inside a group, pictures anchored to a fixed position on the sheet and linked pictures, whose bytes are not in the file, are skipped. Charts are read by [`readCharts()`](../charts/#read-charts). The drawing and image parts count toward `maxPartBytes` and `maxTotalBytes`. [`streamSheetRows`](../reading/#read-a-large-file-row-by-row) does not read images.

## Keep images in a Workbook

[`Workbook.fromBuffer`](../workbook/) and `fromFile` read the pictures of every sheet, and `toBuffer` and `toBlob` write them back in their own format, at the same cells and offsets, with their name and alternative text. A picture stays with its sheet when you rename the sheet or edit cells, and goes with it when you remove the sheet. `Workbook` has no methods to add or remove pictures.

## What it does not do

- `image()` accepts `Uint8Array` or `ArrayBuffer` bytes of PNG, JPEG or GIF; other formats throw.
- A `Workbook` round trip keeps the pictures the reader returns, as above, and writes each one to move with its cells without resizing. When a sheet's drawing also holds something besides pictures and charts anchored to cells, such as a shape, a group or a linked picture, a `Workbook` loaded with [`unknownParts: workbookUnknownParts()`](../workbook/#optional-parts) keeps that whole drawing as it is instead, and moves its anchors when you insert or delete rows and columns. Without it, the pictures are kept and the rest of the drawing is dropped. See [What a round trip keeps](../workbook/#what-a-round-trip-keeps).
- The [streaming writer](../streaming/) takes `images` too. The image bytes are written before the first row, so keep them in memory until the stream ends.
