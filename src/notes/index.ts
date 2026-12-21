import { invalidInput } from '../core/errors';
import { formatRange, parseRange } from '../core/cell-ref';
import { escapeCellText, escapeXml } from '../core/xml-escape';
import { XML_NS } from '../core/constants';
import { EXCEL_LIMITS } from '../core/date-utils';
import { checkNumber } from '../core/sheet-setup';
import { MAX_NOTE_PIXELS, NOTE_SIZE, nextNumber } from '../core/drawings';
import type {
  AttachmentPackage,
  PackageCounters,
  PreparedAttachment,
  SheetNote,
} from '../core/drawings';
import type { Note } from '../core/types';

export type { SheetNote } from '../core/drawings';

export interface NoteOptions {
  author?: string;
  width?: number;
  height?: number;
  visible?: boolean;
}

const DEFAULT_COLUMN_PIXELS = 64;
const DEFAULT_ROW_PIXELS = 20;
const POINTS_PER_PIXEL = 0.75;
const SHAPES_PER_BLOCK = 1024;

const VML_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.vmlDrawing';
const COMMENTS_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml';
const RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';

const positionOf = (cell: string) => parseRange(cell).start;

const spanAfter = (start: number, offset: number, length: number, unit: number) => [
  start + Math.floor((offset + length) / unit),
  (offset + length) % unit,
];

const shapeXml = (entry: Note, shapeId: number, zIndex: number): string => {
  const { row, col } = positionOf(entry.cell);
  const width = entry.width ?? NOTE_SIZE.width;
  const height = entry.height ?? NOTE_SIZE.height;
  const left = col + 1;
  const leftOffset = 15;
  const top = Math.max(row - 1, 0);
  const topOffset = row > 0 ? 10 : 2;
  const [right, rightOffset] = spanAfter(left, leftOffset, width, DEFAULT_COLUMN_PIXELS);
  const [bottom, bottomOffset] = spanAfter(top, topOffset, height, DEFAULT_ROW_PIXELS);
  const points = (pixels: number) => `${pixels * POINTS_PER_PIXEL}pt`;
  const style = `position:absolute;margin-left:${points(left * DEFAULT_COLUMN_PIXELS + leftOffset)};margin-top:${points(top * DEFAULT_ROW_PIXELS + topOffset)};width:${points(width)};height:${points(height)};z-index:${zIndex}${entry.visible ? '' : ';visibility:hidden'}`;
  return `<v:shape id="_x0000_s${shapeId}" type="#_x0000_t202" style="${style}" fillcolor="#ffffe1" o:insetmode="auto"><v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>${[left, leftOffset, top, topOffset, right, rightOffset, bottom, bottomOffset].join(', ')}</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>${row}</x:Row><x:Column>${col}</x:Column>${entry.visible ? '<x:Visible/>' : ''}</x:ClientData></v:shape>`;
};

export interface LegacyComment extends Note {
  uid?: string;
}

const REVISION_NAMESPACES =
  ' xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="xr" xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision"';

export const notesOf = (items: readonly SheetNote[]): Note[] => {
  const seen = new Set<string>();
  return items.map(item => {
    if (seen.has(item.note.cell)) throw invalidInput(`Two notes on cell ${item.note.cell}`);
    seen.add(item.note.cell);
    return item.note;
  });
};

export const commentsAttachment = (
  entries: readonly LegacyComment[],
  counters: PackageCounters
): PreparedAttachment => {
  const notes = [...entries].sort((a, b) => {
    const first = positionOf(a.cell);
    const second = positionOf(b.cell);
    return first.row - second.row || first.col - second.col;
  });
  const number = nextNumber(counters, 'comments');
  const blocks = Math.ceil((notes.length + 1) / SHAPES_PER_BLOCK);
  const firstBlock = nextNumber(counters, 'vmlBlock', blocks) - blocks + 1;
  const authors = [...new Set(notes.map(entry => entry.author ?? ''))];
  const commentsPath = `xl/comments${number}.xml`;
  const vmlPath = `xl/drawings/vmlDrawing${number}.vml`;

  const commentsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<comments xmlns="${XML_NS.spreadsheetml}"${notes.some(entry => entry.uid) ? REVISION_NAMESPACES : ''}><authors>${authors
    .map(author => `<author>${escapeXml(author)}</author>`)
    .join('')}</authors><commentList>${notes
    .map(
      entry =>
        `<comment ref="${entry.cell}" authorId="${authors.indexOf(entry.author ?? '')}"${entry.uid ? ` shapeId="0" xr:uid="${entry.uid}"` : ''}><text><r><rPr><sz val="9"/><color indexed="81"/><rFont val="Tahoma"/><family val="2"/></rPr><t xml:space="preserve">${escapeCellText(entry.text)}</t></r></text></comment>`
    )
    .join('')}</commentList></comments>`;

  const vmlXml = `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="${Array.from({ length: blocks }, (_, index) => firstBlock + index).join(',')}"/></o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>${notes
    .map((entry, index) => shapeXml(entry, firstBlock * SHAPES_PER_BLOCK + index + 1, index + 1))
    .join('')}</xml>`;

  return {
    parts: [
      [commentsPath, commentsXml],
      [vmlPath, vmlXml],
    ],
    defaults: [['vml', VML_CONTENT_TYPE]],
    overrides: [[commentsPath, COMMENTS_CONTENT_TYPE]],
    relationships: [
      [`${RELATIONSHIPS}vmlDrawing`, `../drawings/vmlDrawing${number}.vml`],
      [`${RELATIONSHIPS}comments`, `../comments${number}.xml`],
    ],
    sheetXml: ([vmlId]) => `\n  <legacyDrawing r:id="${vmlId}"/>`,
  };
};

const notesPackage: AttachmentPackage<SheetNote> = {
  prepare: (items, counters) => commentsAttachment(notesOf(items), counters),
  stream: (items, counters, sheet) => {
    const { parts, ...prepared } = notesPackage.prepare(items, counters, sheet);
    return { ...prepared, parts: [], finishStream: () => ({ parts }) };
  },
};

export const note = (cell: string, text: string, options: NoteOptions = {}): SheetNote => {
  const range = parseRange(cell);
  if (range.start.row !== range.end.row || range.start.col !== range.end.col) {
    throw invalidInput(`A note goes on one cell, not the range ${cell}`);
  }
  if (typeof text !== 'string') throw invalidInput(`The note on ${cell} needs text`);
  if (text.length > EXCEL_LIMITS.MAX_CELL_LENGTH) {
    throw invalidInput(
      `The note on ${cell} has ${text.length} characters, over Excel's limit of ${EXCEL_LIMITS.MAX_CELL_LENGTH}`
    );
  }
  const { author, width, height, visible } = options;
  if (author !== undefined && typeof author !== 'string') {
    throw invalidInput(`The author of the note on ${cell} must be a string`);
  }
  if (visible !== undefined && typeof visible !== 'boolean') {
    throw invalidInput(`visible on the note on ${cell} must be true or false`);
  }
  const entry: Note = {
    cell: formatRange(range),
    text,
    ...(author ? { author } : {}),
    ...(width === undefined ? {} : { width: checkNumber('Note width', width, 1, MAX_NOTE_PIXELS) }),
    ...(height === undefined
      ? {}
      : { height: checkNumber('Note height', height, 1, MAX_NOTE_PIXELS) }),
    ...(visible ? { visible } : {}),
  };
  return { note: entry, notesPackage };
};
