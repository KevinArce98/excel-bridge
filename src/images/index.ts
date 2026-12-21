import { invalidInput } from '../core/errors';
import { parseRange } from '../core/cell-ref';
import { escapeXmlAttr } from '../core/xml-escape';
import { XML_NS } from '../core/constants';
import { nextNumber } from '../core/drawings';
import type { AttachmentPackage, SheetImage } from '../core/drawings';
import type { ImageAnchorPoint, ParsedImage } from '../reader/images';

export type { SheetImage } from '../core/drawings';

export interface ImageOptions {
  width?: number;
  height?: number;
  name?: string;
  description?: string;
}

interface ImageFormat {
  extension: SheetImage['extension'];
  contentType: string;
  width: number;
  height: number;
}

const DRAWING_NS = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const DRAWINGML_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const IMAGE_RELATIONSHIP =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
const DRAWING_RELATIONSHIP =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing';
const DRAWING_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.drawing+xml';

const drawingPackage: AttachmentPackage<SheetImage> = {
  prepare: (images, counters) => {
    const drawingNumber = nextNumber(counters, 'drawing');
    const lastMediaNumber = nextNumber(counters, 'media', images.length);
    const mediaFiles = images.map((entry, index) => {
      if (!(entry.data instanceof Uint8Array) || typeof entry.anchorXml !== 'function') {
        throw invalidInput('Create each entry of images with image()');
      }
      return `image${lastMediaNumber - images.length + index + 1}.${entry.extension}`;
    });
    const drawingPath = `xl/drawings/drawing${drawingNumber}.xml`;
    const drawingXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="${DRAWING_NS}" xmlns:a="${DRAWINGML_NS}" xmlns:r="${XML_NS.relationships}">${images
      .map((entry, index) => entry.anchorXml(index + 1, `rId${index + 1}`))
      .join('')}
</xdr:wsDr>`;
    const relsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${XML_NS.main_rel}">${mediaFiles
      .map(
        (file, index) =>
          `\n  <Relationship Id="rId${index + 1}" Type="${IMAGE_RELATIONSHIP}" Target="../media/${file}"/>`
      )
      .join('')}
</Relationships>`;
    return {
      parts: [
        [drawingPath, drawingXml],
        [`xl/drawings/_rels/drawing${drawingNumber}.xml.rels`, relsXml],
        ...images.map((entry, index) => [`xl/media/${mediaFiles[index]}`, entry.data] as const),
      ],
      defaults: images.map(entry => [entry.extension, entry.contentType] as const),
      overrides: [[drawingPath, DRAWING_CONTENT_TYPE]],
      relationships: [[DRAWING_RELATIONSHIP, `../drawings/drawing${drawingNumber}.xml`]],
      sheetXml: ([relationshipId]) => `\n  <drawing r:id="${relationshipId}"/>`,
    };
  },
};

const EMU_PER_PIXEL = 9525;
const MAX_PIXELS = 32767;

const readUint16BE = (bytes: Uint8Array, at: number): number => (bytes[at] << 8) | bytes[at + 1];
const readUint16LE = (bytes: Uint8Array, at: number): number => bytes[at] | (bytes[at + 1] << 8);
const readUint32BE = (bytes: Uint8Array, at: number): number =>
  ((bytes[at] << 24) >>> 0) + (bytes[at + 1] << 16) + (bytes[at + 2] << 8) + bytes[at + 3];

const PNG_SIGNATURE = [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a];
const JPEG_FRAME_MARKERS = new Set([
  0xc0, 0xc1, 0xc2, 0xc3, 0xc5, 0xc6, 0xc7, 0xc9, 0xca, 0xcb, 0xcd, 0xce, 0xcf,
]);

const jpegSize = (bytes: Uint8Array): { width: number; height: number } | undefined => {
  let offset = 2;
  while (offset + 9 < bytes.length) {
    if (bytes[offset] !== 0xff) return undefined;
    const marker = bytes[offset + 1];
    if (marker === 0xff) {
      offset++;
      continue;
    }
    if (JPEG_FRAME_MARKERS.has(marker)) {
      return { height: readUint16BE(bytes, offset + 5), width: readUint16BE(bytes, offset + 7) };
    }
    offset += 2 + readUint16BE(bytes, offset + 2);
  }
  return undefined;
};

const detectFormat = (bytes: Uint8Array): ImageFormat => {
  if (bytes.length >= 24 && PNG_SIGNATURE.every((byte, index) => bytes[index] === byte)) {
    return {
      extension: 'png',
      contentType: 'image/png',
      width: readUint32BE(bytes, 16),
      height: readUint32BE(bytes, 20),
    };
  }
  if (bytes.length >= 10 && bytes[0] === 0x47 && bytes[1] === 0x49 && bytes[2] === 0x46) {
    return {
      extension: 'gif',
      contentType: 'image/gif',
      width: readUint16LE(bytes, 6),
      height: readUint16LE(bytes, 8),
    };
  }
  if (bytes.length >= 4 && bytes[0] === 0xff && bytes[1] === 0xd8) {
    const size = jpegSize(bytes);
    if (size) return { extension: 'jpeg', contentType: 'image/jpeg', ...size };
  }
  throw invalidInput('Unsupported image: use PNG, JPEG or GIF bytes');
};

const checkPixels = (label: string, value: number): number => {
  if (!Number.isInteger(value) || value < 1 || value > MAX_PIXELS) {
    throw invalidInput(
      `Image ${label} ${value} must be a whole number of pixels from 1 to ${MAX_PIXELS}`
    );
  }
  return value;
};

const marker = (
  tag: 'from' | 'to',
  {
    col,
    row,
    colOffset = 0,
    rowOffset = 0,
  }: Partial<ImageAnchorPoint> & { col: number; row: number }
): string =>
  `<xdr:${tag}><xdr:col>${col}</xdr:col><xdr:colOff>${colOffset * EMU_PER_PIXEL}</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>${rowOffset * EMU_PER_PIXEL}</xdr:rowOff></xdr:${tag}>`;

const extentOf = (width: number, height: number): string =>
  `cx="${width * EMU_PER_PIXEL}" cy="${height * EMU_PER_PIXEL}"`;

const anchorXml =
  (
    from: ImageAnchorPoint | { col: number; row: number },
    to: ImageAnchorPoint | { col: number; row: number } | undefined,
    extent: string,
    name: string | undefined,
    description: string | undefined
  ): SheetImage['anchorXml'] =>
  (pictureId, relationshipId) => {
    const pictureName = escapeXmlAttr(name ?? `Picture ${pictureId}`);
    const descriptionAttribute = description ? ` descr="${escapeXmlAttr(description)}"` : '';
    const picture = `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${pictureId + 1}" name="${pictureName}"${descriptionAttribute}/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="${relationshipId}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext ${extent}/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/>`;
    return to
      ? `\n  <xdr:twoCellAnchor editAs="oneCell">${marker('from', from)}${marker('to', to)}${picture}</xdr:twoCellAnchor>`
      : `\n  <xdr:oneCellAnchor>${marker('from', from)}<xdr:ext ${extent}/>${picture}</xdr:oneCellAnchor>`;
  };

export const image = (
  data: Uint8Array | ArrayBuffer,
  range: string,
  options: ImageOptions = {}
): SheetImage => {
  const bytes = data instanceof Uint8Array ? data : new Uint8Array(data);
  const format = detectFormat(bytes);
  const { start, end } = parseRange(range);
  const singleCell = start.row === end.row && start.col === end.col;
  const width = checkPixels('width', options.width ?? format.width);
  const height = checkPixels('height', options.height ?? format.height);

  return {
    extension: format.extension,
    contentType: format.contentType,
    data: bytes,
    drawingPackage,
    anchorXml: anchorXml(
      start,
      singleCell ? undefined : { col: end.col + 1, row: end.row + 1 },
      extentOf(width, height),
      options.name,
      options.description
    ),
  };
};

export const restoreImage = (parsed: ParsedImage): SheetImage => ({
  extension: parsed.extension as SheetImage['extension'],
  contentType: parsed.contentType,
  data: parsed.data,
  drawingPackage,
  anchorXml: anchorXml(
    parsed.from,
    parsed.to,
    extentOf(parsed.width ?? 0, parsed.height ?? 0),
    parsed.name,
    parsed.description
  ),
});
