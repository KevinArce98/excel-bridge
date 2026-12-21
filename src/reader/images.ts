import { EXCEL_LIMITS } from '../core/date-utils';
import { relationshipsPathFor, resolvePartPath } from '../core/package-paths';
import { extractBinaryParts, extractParts } from '../core/zip-manager';
import type { PartBudget } from '../core/zip-manager';
import { columnIndexToLetter, extractText, toArray } from './cells';
import { parseXml } from './xml';
import type { XmlTree } from './xml';

export interface ImageAnchorPoint {
  col: number;
  row: number;
  colOffset: number;
  rowOffset: number;
}

export interface ParsedImage {
  data: Uint8Array;
  extension: string;
  contentType: string;
  range: string;
  from: ImageAnchorPoint;
  to?: ImageAnchorPoint;
  width?: number;
  height?: number;
  name?: string;
  description?: string;
}

export interface ImageArchive {
  bytes: Uint8Array;
  files: Record<string, string>;
  sheetPaths: Array<string | undefined>;
  budget: PartBudget;
}

export interface ReadImagesPart {
  readonly kind: 'readImages';
  readonly read: (archive: ImageArchive) => Array<ParsedImage[] | undefined>;
}

type PlacedPicture = Omit<ParsedImage, 'data' | 'extension' | 'contentType'> & {
  media: string;
  order: number;
};

const EMU_PER_PIXEL = 9525;
const DRAWING_RELATIONSHIP = /\/drawing$/;
const IMAGE_RELATIONSHIP = /\/image$/;

export const child = (element: unknown, name: string): XmlTree[string] => {
  if (!element || typeof element !== 'object') return undefined;
  for (const key of Object.keys(element)) {
    if (key === name || key.endsWith(`:${name}`)) return (element as XmlTree)[key];
  }
  return undefined;
};

export const parseOptional = (xml: string | undefined): XmlTree | undefined => {
  if (!xml) return undefined;
  try {
    return parseXml(xml);
  } catch {
    return undefined;
  }
};

export const directoryOf = (path: string): string => path.slice(0, path.lastIndexOf('/'));

const relsPathFor = relationshipsPathFor;

export const relationshipTargets = (
  xml: string | undefined,
  base: string,
  type: RegExp
): Map<string, string> => {
  const targets = new Map<string, string>();
  for (const relationship of toArray(parseOptional(xml)?.Relationships?.Relationship)) {
    if (relationship?.TargetMode === 'External' || !type.test(String(relationship?.Type))) continue;
    targets.set(String(relationship.Id), resolvePartPath(base, String(relationship.Target)));
  }
  return targets;
};

export const pixels = (emu: unknown): number => {
  const value = Number(emu);
  return Number.isFinite(value) ? Math.round(value / EMU_PER_PIXEL) : 0;
};

export const pointOf = (marker: unknown): ImageAnchorPoint | undefined => {
  const index = (name: string) => {
    const text = extractText(child(marker, name)).trim();
    return text === '' ? NaN : Number(text);
  };
  const col = index('col');
  const row = index('row');
  const inGrid =
    Number.isInteger(col) &&
    Number.isInteger(row) &&
    col >= 0 &&
    row >= 0 &&
    col < EXCEL_LIMITS.MAX_COLS &&
    row < EXCEL_LIMITS.MAX_ROWS;
  if (!inGrid) return undefined;
  return {
    col,
    row,
    colOffset: pixels(extractText(child(marker, 'colOff'))),
    rowOffset: pixels(extractText(child(marker, 'rowOff'))),
  };
};

const cellName = (col: number, row: number): string => `${columnIndexToLetter(col)}${row + 1}`;

export const rangeOf = (from: ImageAnchorPoint, to?: ImageAnchorPoint): string => {
  const start = cellName(from.col, from.row);
  if (!to) return start;
  const lastCol = Math.max(from.col, to.colOffset > 0 ? to.col : to.col - 1);
  const lastRow = Math.max(from.row, to.rowOffset > 0 ? to.row : to.row - 1);
  const end = cellName(lastCol, lastRow);
  return end === start ? start : `${start}:${end}`;
};

const picturesOf = (
  anchor: unknown,
  twoCell: boolean,
  media: Map<string, string>
): PlacedPicture[] => {
  const from = pointOf(child(anchor, 'from'));
  const to = twoCell ? pointOf(child(anchor, 'to')) : undefined;
  if (!from || (twoCell && !to)) return [];

  return toArray(child(anchor, 'pic')).flatMap((picture: unknown) => {
    const embed = child(child(child(picture, 'blipFill'), 'blip'), 'embed');
    const path = embed === undefined ? undefined : media.get(String(embed));
    if (!path) return [];
    const properties = child(child(picture, 'nvPicPr'), 'cNvPr');
    const extent = twoCell
      ? child(child(child(picture, 'spPr'), 'xfrm'), 'ext')
      : child(anchor, 'ext');
    const width = pixels(child(extent, 'cx'));
    const height = pixels(child(extent, 'cy'));
    const name = child(properties, 'name');
    const description = child(properties, 'descr');
    return [
      {
        media: path,
        order: Number(child(properties, 'id')) || 0,
        range: rangeOf(from, to),
        from,
        ...(to ? { to } : {}),
        ...(width > 0 && height > 0 ? { width, height } : {}),
        ...(typeof name === 'string' && name ? { name } : {}),
        ...(typeof description === 'string' && description ? { description } : {}),
      },
    ];
  });
};

export const contentTypeOf = (
  types: XmlTree | undefined,
  path: string,
  extension: string
): string => {
  const override = toArray(types?.Override).find(
    (entry: XmlTree) => String(entry?.PartName).replace(/^\//, '') === path
  );
  const fallback = toArray(types?.Default).find(
    (entry: XmlTree) => String(entry?.Extension).toLowerCase() === extension
  );
  return String(override?.ContentType ?? fallback?.ContentType ?? `image/${extension}`);
};

const readSheetImages = ({
  bytes,
  files,
  sheetPaths,
  budget,
}: ImageArchive): Array<ParsedImage[] | undefined> => {
  const drawingPaths = sheetPaths.map(path =>
    path
      ? [
          ...relationshipTargets(
            files[relsPathFor(path)],
            directoryOf(path),
            DRAWING_RELATIONSHIP
          ).values(),
        ][0]
      : undefined
  );
  const wanted = new Set(drawingPaths.filter((path): path is string => path !== undefined));
  if (wanted.size === 0) return sheetPaths.map(() => undefined);

  const drawingFiles = extractParts(
    bytes,
    path => wanted.has(path) || [...wanted].some(drawing => relsPathFor(drawing) === path),
    budget
  );
  const placed = new Map<string, PlacedPicture[]>();
  for (const drawing of wanted) {
    const media = relationshipTargets(
      drawingFiles[relsPathFor(drawing)],
      directoryOf(drawing),
      IMAGE_RELATIONSHIP
    );
    const root = child(parseOptional(drawingFiles[drawing]), 'wsDr');
    placed.set(
      drawing,
      [
        ...toArray(child(root, 'twoCellAnchor')).flatMap(anchor => picturesOf(anchor, true, media)),
        ...toArray(child(root, 'oneCellAnchor')).flatMap(anchor =>
          picturesOf(anchor, false, media)
        ),
      ].sort((first, second) => first.order - second.order)
    );
  }

  const mediaPaths = new Set([...placed.values()].flat().map(picture => picture.media));
  const media = extractBinaryParts(bytes, path => mediaPaths.has(path), budget);
  const types = parseOptional(files['[Content_Types].xml'])?.Types;

  return drawingPaths.map(drawing => {
    const images = (drawing ? (placed.get(drawing) ?? []) : []).flatMap(
      ({ media: path, order: _order, ...picture }) => {
        const data = media[path];
        if (!data) return [];
        const written = path.slice(path.lastIndexOf('.') + 1).toLowerCase();
        const extension = written === 'jpg' ? 'jpeg' : written;
        return [{ data, extension, contentType: contentTypeOf(types, path, written), ...picture }];
      }
    );
    return images.length > 0 ? images : undefined;
  });
};

export const readImages = (): ReadImagesPart => ({ kind: 'readImages', read: readSheetImages });
