import { invalidInput } from '../core/errors';
import { parseRange } from '../core/cell-ref';
import { escapeXmlAttr } from '../core/xml-escape';
import { anchorElement, drawingPackage, extentOf, nextNumber } from '../core/drawings';
import type { AnchorPoint, SheetImage, SheetImageAnchor } from '../core/drawings';
import type { ParsedImage } from '../reader/images';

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

const IMAGE_RELATIONSHIP =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';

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

const anchorXml =
  (
    from: AnchorPoint,
    to: AnchorPoint | undefined,
    extent: string,
    name: string | undefined,
    description: string | undefined
  ): SheetImage['anchorXml'] =>
  (pictureId, relationshipId) => {
    const pictureName = escapeXmlAttr(name ?? `Picture ${pictureId}`);
    const descriptionAttribute = description ? ` descr="${escapeXmlAttr(description)}"` : '';
    const picture = `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${pictureId + 1}" name="${pictureName}"${descriptionAttribute}/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="${relationshipId}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext ${extent}/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>`;
    return anchorElement(from, to, extent, picture, ' editAs="oneCell"');
  };

const placeImage =
  (
    extension: SheetImage['extension'],
    contentType: string,
    data: Uint8Array
  ): SheetImage['place'] =>
  counters => {
    const file = `image${nextNumber(counters, 'media')}.${extension}`;
    return {
      relationship: [IMAGE_RELATIONSHIP, `../media/${file}`],
      parts: [[`xl/media/${file}`, data]],
      defaults: [[extension, contentType]],
    };
  };

const sheetImage = (
  extension: SheetImage['extension'],
  contentType: string,
  data: Uint8Array,
  anchor: SheetImageAnchor
): SheetImage => ({
  extension,
  contentType,
  data,
  anchor,
  drawingPackage,
  place: placeImage(extension, contentType, data),
  anchorXml: anchorXml(
    anchor.from,
    anchor.to,
    extentOf(anchor.width, anchor.height),
    anchor.name,
    anchor.description
  ),
});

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

  return sheetImage(format.extension, format.contentType, bytes, {
    from: start,
    ...(singleCell ? {} : { to: { col: end.col + 1, row: end.row + 1 } }),
    width,
    height,
    ...(options.name === undefined ? {} : { name: options.name }),
    ...(options.description === undefined ? {} : { description: options.description }),
  });
};

export const restoreImage = (parsed: ParsedImage): SheetImage =>
  sheetImage(parsed.extension as SheetImage['extension'], parsed.contentType, parsed.data, {
    from: parsed.from,
    to: parsed.to,
    width: parsed.width ?? 0,
    height: parsed.height ?? 0,
    name: parsed.name,
    description: parsed.description,
  });

export const rebuildImage = ({
  extension,
  contentType,
  data,
  anchor,
}: Pick<SheetImage, 'extension' | 'contentType' | 'data' | 'anchor'>): SheetImage => {
  if (!(data instanceof Uint8Array) || typeof anchor !== 'object' || anchor === null) {
    throw invalidInput('Create each entry of images with image()');
  }
  return sheetImage(extension, contentType, data, anchor);
};
