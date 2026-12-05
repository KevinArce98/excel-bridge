import { invalidInput } from '../core/errors';
import { parseRange } from '../core/cell-ref';
import { escapeXmlAttr } from '../core/xml-escape';
import type { SheetImage } from '../core/drawings';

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

const marker = (tag: 'from' | 'to', col: number, row: number): string =>
  `<xdr:${tag}><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;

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
  const extent = `cx="${width * EMU_PER_PIXEL}" cy="${height * EMU_PER_PIXEL}"`;

  return {
    extension: format.extension,
    contentType: format.contentType,
    data: bytes,
    anchorXml: (pictureId, relationshipId) => {
      const name = escapeXmlAttr(options.name ?? `Picture ${pictureId}`);
      const description = options.description
        ? ` descr="${escapeXmlAttr(options.description)}"`
        : '';
      const picture = `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${pictureId + 1}" name="${name}"${description}/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="${relationshipId}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext ${extent}/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/>`;
      return singleCell
        ? `\n  <xdr:oneCellAnchor>${marker('from', start.col, start.row)}<xdr:ext ${extent}/>${picture}</xdr:oneCellAnchor>`
        : `\n  <xdr:twoCellAnchor editAs="oneCell">${marker('from', start.col, start.row)}${marker('to', end.col + 1, end.row + 1)}${picture}</xdr:twoCellAnchor>`;
    },
  };
};
