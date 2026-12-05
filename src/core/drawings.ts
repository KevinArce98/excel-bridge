import { invalidInput } from './errors';
import { XML_NS } from './constants';

export interface SheetImage {
  readonly extension: 'png' | 'jpeg' | 'gif';
  readonly contentType: string;
  readonly data: Uint8Array;
  readonly anchorXml: (pictureId: number, relationshipId: string) => string;
}

export interface PreparedDrawing {
  drawingNumber: number;
  images: SheetImage[];
  mediaPaths: string[];
}

const DRAWING_NS = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const DRAWINGML_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const IMAGE_RELATIONSHIP =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
export const DRAWING_RELATIONSHIP =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing';
export const DRAWING_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.drawing+xml';

const isSheetImage = (value: unknown): value is SheetImage =>
  typeof value === 'object' &&
  value !== null &&
  typeof (value as SheetImage).anchorXml === 'function' &&
  (value as SheetImage).data instanceof Uint8Array;

export const prepareDrawings = (
  sheetImages: Array<SheetImage[] | undefined>
): Array<PreparedDrawing | undefined> => {
  let drawingNumber = 0;
  let mediaNumber = 0;
  return sheetImages.map(images => {
    if (!images || images.length === 0) return undefined;
    images.forEach(entry => {
      if (!isSheetImage(entry)) throw invalidInput('Create each entry of images with image()');
    });
    drawingNumber++;
    return {
      drawingNumber,
      images,
      mediaPaths: images.map(entry => `xl/media/image${++mediaNumber}.${entry.extension}`),
    };
  });
};

export const drawingPath = (drawing: PreparedDrawing): string =>
  `xl/drawings/drawing${drawing.drawingNumber}.xml`;

export const drawingTargetFor = (drawing?: PreparedDrawing): string | undefined =>
  drawing && `../drawings/drawing${drawing.drawingNumber}.xml`;

export const drawingRelsPath = (drawing: PreparedDrawing): string =>
  `xl/drawings/_rels/drawing${drawing.drawingNumber}.xml.rels`;

export const generateDrawingPartXml = (drawing: PreparedDrawing): string =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="${DRAWING_NS}" xmlns:a="${DRAWINGML_NS}" xmlns:r="${XML_NS.relationships}">${drawing.images
    .map((entry, index) => entry.anchorXml(index + 1, `rId${index + 1}`))
    .join('')}
</xdr:wsDr>`;

export const generateDrawingRelsXml = (drawing: PreparedDrawing): string =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${XML_NS.main_rel}">${drawing.mediaPaths
    .map(
      (path, index) =>
        `\n  <Relationship Id="rId${index + 1}" Type="${IMAGE_RELATIONSHIP}" Target="../media/${path.slice('xl/media/'.length)}"/>`
    )
    .join('')}
</Relationships>`;

export const imageContentTypes = (drawings: Array<PreparedDrawing | undefined>): string => {
  const defaults = new Map<string, string>();
  let overrides = '';
  for (const drawing of drawings) {
    if (!drawing) continue;
    drawing.images.forEach(entry => defaults.set(entry.extension, entry.contentType));
    overrides += `\n  <Override PartName="/${drawingPath(drawing)}" ContentType="${DRAWING_CONTENT_TYPE}"/>`;
  }
  let xml = '';
  defaults.forEach((contentType, extension) => {
    xml += `\n  <Default Extension="${extension}" ContentType="${contentType}"/>`;
  });
  return xml + overrides;
};
