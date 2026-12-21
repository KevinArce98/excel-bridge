import { invalidInput } from './errors';
import { XML_NS } from './constants';
import type { StyleManager } from './style-manager';
import type {
  AutoFilter,
  CellStyle,
  CellValue,
  ChartType,
  Note,
  PivotTableDefinition,
  TableDefinition,
  ThreadedComment,
} from './types';

export type PackageFiles = Record<string, string | Uint8Array>;

export interface PreparedAttachment {
  readonly parts: ReadonlyArray<readonly [string, string | Uint8Array]>;
  readonly defaults?: ReadonlyArray<readonly [string, string]>;
  readonly overrides: ReadonlyArray<readonly [string, string]>;
  readonly relationships: ReadonlyArray<readonly [type: string, target: string]>;
  readonly sheetXml: (relationshipIds: string[]) => string;
  readonly data?: CellValue[][];
  readonly styles?: Record<string, CellStyle>;
  readonly finish?: (files: PackageFiles) => void;
}

export interface FinishedAttachment {
  readonly parts: PreparedAttachment['parts'];
  readonly rows?: ReadonlyArray<readonly [rowIndex: number, cells: CellValue[]]>;
}

export interface StreamedAttachment extends PreparedAttachment {
  readonly row?: (cells: CellValue[], rowIndex: number) => CellValue[];
  readonly finishStream?: (rowCount: number) => FinishedAttachment;
}

export interface PackageCounters {
  readonly counts: Record<string, number>;
  readonly names: Set<string>;
  readonly sheets?: readonly AttachmentSheet[];
  readonly tableStyles?: ReadonlySet<string>;
}

export interface AttachmentSheet {
  readonly data?: CellValue[][];
  readonly styles?: Record<string, CellStyle>;
  readonly mergeCells?: string[];
  readonly options?: { readonly autoFilter?: AutoFilter; readonly name?: string };
  readonly images?: readonly SheetImage[];
  readonly charts?: readonly SheetChart[];
  readonly notes?: readonly SheetNote[];
  readonly tables?: readonly SheetTable[];
  readonly threadedComments?: readonly SheetThreadedComment[];
  readonly pivotTables?: readonly SheetPivotTable[];
}

export interface AttachmentWorkbook {
  readonly names: readonly string[];
  readonly sheets: readonly AttachmentSheet[];
  readonly styles?: StyleManager;
}

export interface AttachmentPackage<Item> {
  readonly prepare: (
    items: readonly Item[],
    counters: PackageCounters,
    sheet: AttachmentSheet,
    workbook?: AttachmentWorkbook
  ) => PreparedAttachment;
  readonly stream?: (
    items: readonly Item[],
    counters: PackageCounters,
    sheet: AttachmentSheet
  ) => StreamedAttachment;
}

export interface SheetImageMarker {
  readonly col: number;
  readonly row: number;
  readonly colOffset?: number;
  readonly rowOffset?: number;
}

export interface SheetImageAnchor {
  readonly from: SheetImageMarker;
  readonly to?: SheetImageMarker;
  readonly width: number;
  readonly height: number;
  readonly name?: string;
  readonly description?: string;
}

export interface DrawingTarget {
  readonly relationship: readonly [type: string, target: string];
  readonly parts: ReadonlyArray<readonly [string, string | Uint8Array]>;
  readonly defaults?: ReadonlyArray<readonly [string, string]>;
  readonly overrides?: ReadonlyArray<readonly [string, string]>;
}

export interface DrawingItem {
  readonly anchorXml: (shapeId: number, relationshipId: string) => string;
  readonly place: (counters: PackageCounters, sheet: AttachmentSheet) => DrawingTarget;
  readonly drawingPackage: AttachmentPackage<DrawingItem>;
}

export interface SheetImage extends DrawingItem {
  readonly extension: 'png' | 'jpeg' | 'gif';
  readonly contentType: string;
  readonly data: Uint8Array;
  readonly anchor: SheetImageAnchor;
}

export interface SheetChart extends DrawingItem {
  readonly chartType: ChartType | 'unknown';
}

export interface SheetNote {
  readonly note: Readonly<Note>;
  readonly notesPackage: AttachmentPackage<SheetNote>;
}

export interface SheetTable {
  readonly table: Readonly<TableDefinition>;
  readonly tablePackage: AttachmentPackage<SheetTable>;
}

export interface AnchorPoint {
  readonly col: number;
  readonly row: number;
  readonly colOffset?: number;
  readonly rowOffset?: number;
}

export interface SheetThreadedComment {
  readonly threadedComment: Readonly<ThreadedComment>;
  readonly threadedCommentPackage: AttachmentPackage<SheetThreadedComment>;
}

export interface SheetPivotTable {
  readonly pivotTable: Readonly<PivotTableDefinition>;
  readonly pivotTablePackage: AttachmentPackage<SheetPivotTable>;
}

const ATTACHMENT_LISTS = [
  [['images', 'charts'], 'drawingPackage'],
  [['threadedComments'], 'threadedCommentPackage'],
  [['notes'], 'notesPackage'],
  [['tables'], 'tablePackage'],
  [['pivotTables'], 'pivotTablePackage'],
] as const;

export const NOTE_SIZE = { width: 144, height: 79 } as const;

export const MAX_NOTE_PIXELS = 4000;

export const EMU_PER_PIXEL = 9525;

const DRAWING_NS = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
export const DRAWINGML_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const DRAWING_RELATIONSHIP =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing';
const DRAWING_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.drawing+xml';

export const newPackageCounters = (sheets?: readonly AttachmentSheet[]): PackageCounters => ({
  counts: {},
  names: new Set(),
  sheets,
});

export const nextNumber = (counters: PackageCounters, kind: string, step = 1): number =>
  (counters.counts[kind] = (counters.counts[kind] ?? 0) + step);

const anchorMarker = (
  tag: 'from' | 'to',
  { col, row, colOffset = 0, rowOffset = 0 }: AnchorPoint
): string =>
  `<xdr:${tag}><xdr:col>${col}</xdr:col><xdr:colOff>${colOffset * EMU_PER_PIXEL}</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>${rowOffset * EMU_PER_PIXEL}</xdr:rowOff></xdr:${tag}>`;

export const extentOf = (width: number, height: number): string =>
  `cx="${width * EMU_PER_PIXEL}" cy="${height * EMU_PER_PIXEL}"`;

export const anchorElement = (
  from: AnchorPoint,
  to: AnchorPoint | undefined,
  extent: string,
  content: string,
  twoCellAttributes: string
): string =>
  to
    ? `\n  <xdr:twoCellAnchor${twoCellAttributes}>${anchorMarker('from', from)}${anchorMarker('to', to)}${content}<xdr:clientData/></xdr:twoCellAnchor>`
    : `\n  <xdr:oneCellAnchor>${anchorMarker('from', from)}<xdr:ext ${extent}/>${content}<xdr:clientData/></xdr:oneCellAnchor>`;

export const drawingPackage: AttachmentPackage<DrawingItem> = {
  prepare: (items, counters, sheet) => {
    const drawingNumber = nextNumber(counters, 'drawing');
    const targets = items.map(item => item.place(counters, sheet));
    const drawingPath = `xl/drawings/drawing${drawingNumber}.xml`;
    const drawingXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="${DRAWING_NS}" xmlns:a="${DRAWINGML_NS}" xmlns:r="${XML_NS.relationships}">${items
      .map((item, index) => item.anchorXml(index + 1, `rId${index + 1}`))
      .join('')}
</xdr:wsDr>`;
    const relsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${XML_NS.main_rel}">${targets
      .map(
        ({ relationship: [type, target] }, index) =>
          `\n  <Relationship Id="rId${index + 1}" Type="${type}" Target="${target}"/>`
      )
      .join('')}
</Relationships>`;
    return {
      parts: [
        [drawingPath, drawingXml],
        [`xl/drawings/_rels/drawing${drawingNumber}.xml.rels`, relsXml],
        ...targets.flatMap(target => target.parts),
      ],
      defaults: targets.flatMap(target => target.defaults ?? []),
      overrides: [
        [drawingPath, DRAWING_CONTENT_TYPE],
        ...targets.flatMap(target => target.overrides ?? []),
      ],
      relationships: [[DRAWING_RELATIONSHIP, `../drawings/drawing${drawingNumber}.xml`]],
      sheetXml: ([relationshipId]) => `\n  <drawing r:id="${relationshipId}"/>`,
    };
  },
};

export const prepareAttachments = (
  counters: PackageCounters,
  sheet: AttachmentSheet,
  workbook?: AttachmentWorkbook,
  streaming = false
): StreamedAttachment[] => {
  let current = sheet;
  return ATTACHMENT_LISTS.flatMap(([lists, key]) => {
    const groups = lists.map(
      list =>
        [
          list,
          (sheet[list] ?? []) as unknown as ReadonlyArray<Record<string, unknown> | undefined>,
        ] as const
    );
    const items = groups.flatMap(([, entries]) => entries);
    if (items.length === 0) return [];
    if (lists[0] === 'notes' && sheet.threadedComments?.length) return [];
    const attachmentPackage = items[0]?.[key] as AttachmentPackage<unknown> | undefined;
    for (const [list, entries] of groups) {
      if (
        entries.length > 0 &&
        (!attachmentPackage || entries.some(item => item?.[key] !== attachmentPackage))
      ) {
        throw invalidInput(`Create each entry of ${list} with ${list.slice(0, -1)}()`);
      }
    }
    const chosen = attachmentPackage as AttachmentPackage<unknown>;
    const prepared: StreamedAttachment =
      streaming && chosen.stream
        ? chosen.stream(items, counters, current)
        : chosen.prepare(items, counters, current, workbook);
    if (prepared.data || prepared.styles) {
      current = {
        ...current,
        data: prepared.data ?? current.data,
        styles: prepared.styles ?? current.styles,
      };
    }
    return [prepared];
  });
};

export const addWorkbookRelationship = (files: PackageFiles, type: string, target: string) => {
  const path = 'xl/_rels/workbook.xml.rels';
  const rels = String(files[path]);
  const used = [...rels.matchAll(/Id="rId(\d+)"/g)].map(match => Number(match[1]));
  const id = `rId${Math.max(0, ...used) + 1}`;
  files[path] = rels.replace(
    '</Relationships>',
    `  <Relationship Id="${id}" Type="${type}" Target="${target}"/>\n</Relationships>`
  );
  return id;
};

export const attachmentContentTypes = (sheets: PreparedAttachment[][]): string => {
  const defaults = new Map<string, string>();
  let overrides = '';
  for (const attachment of sheets.flat()) {
    attachment.defaults?.forEach(([extension, contentType]) =>
      defaults.set(extension, contentType)
    );
    for (const [path, contentType] of attachment.overrides) {
      overrides += `\n  <Override PartName="/${path}" ContentType="${contentType}"/>`;
    }
  }
  let xml = '';
  defaults.forEach((contentType, extension) => {
    xml += `\n  <Default Extension="${extension}" ContentType="${contentType}"/>`;
  });
  return xml + overrides;
};
