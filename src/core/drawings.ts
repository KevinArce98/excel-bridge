import { invalidInput } from './errors';

export interface PreparedDrawing {
  readonly parts: ReadonlyArray<readonly [string, string | Uint8Array]>;
  readonly contentTypes: ReadonlyArray<readonly [string, string]>;
  readonly override: readonly [string, string];
  readonly relationship: { readonly target: string; readonly type: string };
}

export interface DrawingPackage {
  readonly prepare: (
    drawingNumber: number,
    images: readonly SheetImage[],
    firstMediaNumber: number
  ) => PreparedDrawing;
}

export interface SheetImage {
  readonly extension: 'png' | 'jpeg' | 'gif';
  readonly contentType: string;
  readonly data: Uint8Array;
  readonly anchorXml: (pictureId: number, relationshipId: string) => string;
  readonly drawingPackage: DrawingPackage;
}

export const prepareDrawings = (
  sheetImages: Array<readonly SheetImage[] | undefined>
): Array<PreparedDrawing | undefined> => {
  let drawingNumber = 0;
  let mediaNumber = 0;
  return sheetImages.map(images => {
    if (!images || images.length === 0) return undefined;
    const drawingPackage = images[0]?.drawingPackage;
    if (!drawingPackage || images.some(entry => entry?.drawingPackage !== drawingPackage)) {
      throw invalidInput('Create each entry of images with image()');
    }
    const prepared = drawingPackage.prepare(++drawingNumber, images, mediaNumber + 1);
    mediaNumber += images.length;
    return prepared;
  });
};

export const imageContentTypes = (drawings: Array<PreparedDrawing | undefined>): string => {
  const defaults = new Map<string, string>();
  let overrides = '';
  for (const drawing of drawings) {
    if (!drawing) continue;
    drawing.contentTypes.forEach(([extension, contentType]) =>
      defaults.set(extension, contentType)
    );
    overrides += `\n  <Override PartName="/${drawing.override[0]}" ContentType="${drawing.override[1]}"/>`;
  }
  let xml = '';
  defaults.forEach((contentType, extension) => {
    xml += `\n  <Default Extension="${extension}" ContentType="${contentType}"/>`;
  });
  return xml + overrides;
};
