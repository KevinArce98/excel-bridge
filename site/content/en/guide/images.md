---
title: Add images
description: Place PNG, JPEG and GIF images on a sheet with image(), anchored to one cell or stretched over a range.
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

## What it does not do

- `image()` accepts `Uint8Array` or `ArrayBuffer` bytes of PNG, JPEG or GIF; other formats throw.
- The reader does not return images, and a [`Workbook`](../workbook/) round trip drops them. To keep the images of an existing file, edit it with a [template](../templates/) instead.
- The [streaming writer](../streaming/) takes `images` too. The image bytes are written before the first row, so keep them in memory until the stream ends.
