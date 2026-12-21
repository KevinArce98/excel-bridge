import { strToU8, unzipSync, zipSync } from 'fflate';
import { concat, f64, u16, u32 } from './xls';
import type { Bytes } from './xls';

export const BRT = {
  ROW_HEADER: 0x0000,
  CELL_BLANK: 0x0001,
  CELL_RK: 0x0002,
  CELL_ERROR: 0x0003,
  CELL_BOOL: 0x0004,
  CELL_REAL: 0x0005,
  CELL_STRING: 0x0006,
  CELL_SHARED_STRING: 0x0007,
  FORMULA_STRING: 0x0008,
  FORMULA_NUMBER: 0x0009,
  FORMULA_BOOL: 0x000a,
  FORMULA_ERROR: 0x000b,
  SHORT_BLANK: 0x000c,
  SHORT_RK: 0x000d,
  SHORT_ERROR: 0x000e,
  SHORT_BOOL: 0x000f,
  SHORT_REAL: 0x0010,
  SHORT_STRING: 0x0011,
  SHORT_SHARED_STRING: 0x0012,
  SST_ITEM: 0x0013,
  FONT: 0x002b,
  FMT: 0x002c,
  FILL: 0x002d,
  BORDER: 0x002e,
  XF: 0x002f,
  STYLE: 0x0030,
  COL_INFO: 0x003c,
  SHORT_RICH_STRING: 0x003d,
  CELL_RICH_STRING: 0x003e,
  BEGIN_SHEET: 0x0081,
  END_SHEET: 0x0082,
  BEGIN_BOOK: 0x0083,
  END_BOOK: 0x0084,
  BEGIN_WS_VIEW: 0x0089,
  BEGIN_SHEET_DATA: 0x0091,
  END_SHEET_DATA: 0x0092,
  WS_DIM: 0x0094,
  PANE: 0x0097,
  WB_PROP: 0x0099,
  BUNDLE_SH: 0x009c,
  BOOK_VIEW: 0x009e,
  BEGIN_SST: 0x009f,
  MERGE_CELL: 0x00b0,
  BEGIN_MERGE_CELLS: 0x00b1,
  BEGIN_CELL_XFS: 0x0269,
  END_CELL_XFS: 0x026a,
  BEGIN_CELL_STYLE_XFS: 0x0272,
  END_CELL_STYLE_XFS: 0x0273,
} as const;

export const recordHeader = (type: number, size: number): number[] => {
  const header = type < 0x80 ? [type] : [(type & 0x7f) | 0x80, type >> 7];
  let remaining = size;
  do {
    const low = remaining & 0x7f;
    remaining >>>= 7;
    header.push(remaining ? low | 0x80 : low);
  } while (remaining);
  return header;
};

export const brt = (type: number, ...payload: Bytes[]): Uint8Array => {
  const body = concat(payload);
  return concat([recordHeader(type, body.length), body]);
};

export const wide = (text: string): number[] => [
  ...u32(text.length),
  ...[...text].flatMap(character => {
    const units: number[] = [];
    for (let index = 0; index < character.length; index++) {
      units.push(...u16(character.charCodeAt(index)));
    }
    return units;
  }),
];

export const cell = (column: number, xf = 0): number[] => [
  ...u32(column),
  ...u16(xf & 0xffff),
  (xf >> 16) & 0xff,
  0,
];

export const shortCell = (xf = 0): number[] => [...u16(xf & 0xffff), (xf >> 16) & 0xff, 0];

export const rowHeader = (
  row: number,
  { twips = 300, flags = 0, spans = [] as Array<[number, number]> } = {}
): Uint8Array =>
  brt(
    BRT.ROW_HEADER,
    u32(row),
    u32(0),
    u16(twips),
    [0, flags, 0],
    u32(spans.length),
    ...spans.map(([first, last]) => [...u32(first), ...u32(last)])
  );

export const rk = (value: number): number[] => u32(((value << 2) | 2) >>> 0);

export const numberCell = (column: number, value: number, xf = 0): Uint8Array =>
  brt(BRT.CELL_REAL, cell(column, xf), f64(value));

export const stringCell = (column: number, text: string, xf = 0): Uint8Array =>
  brt(BRT.CELL_STRING, cell(column, xf), wide(text));

export const sheetBin = (records: Uint8Array[], { data = true } = {}): Uint8Array =>
  concat([
    brt(BRT.BEGIN_SHEET),
    ...(data ? [brt(BRT.BEGIN_SHEET_DATA)] : []),
    ...records,
    ...(data ? [brt(BRT.END_SHEET_DATA)] : []),
    brt(BRT.END_SHEET),
  ]);

export interface SheetSpec {
  name: string;
  state?: number;
  relationship?: string;
  tabId?: number;
}

export const workbookBin = (
  sheets: SheetSpec[],
  { flags = 0, extra = [] as Uint8Array[] } = {}
): Uint8Array =>
  concat([
    brt(BRT.BEGIN_BOOK),
    brt(BRT.WB_PROP, u32(flags), u32(0), wide('')),
    ...extra,
    ...sheets.map((sheet, index) =>
      brt(
        BRT.BUNDLE_SH,
        u32(sheet.state ?? 0),
        u32(sheet.tabId ?? index + 1),
        sheet.relationship === undefined ? u32(0xffffffff) : wide(sheet.relationship),
        wide(sheet.name)
      )
    ),
    brt(BRT.END_BOOK),
  ]);

export const stylesBin = (
  formats: Array<[number, string]>,
  xfFormats: number[],
  styleXfFormats: number[] = [0]
): Uint8Array => {
  const xf = (format: number, parent: number) =>
    brt(BRT.XF, u16(parent), u16(format), u16(0), u16(0), u16(0), [0, 0], u16(0x1010), u16(0));
  return concat([
    ...formats.map(([id, code]) => brt(BRT.FMT, u16(id), wide(code))),
    brt(BRT.BEGIN_CELL_STYLE_XFS, u32(styleXfFormats.length)),
    ...styleXfFormats.map(format => xf(format, 0xffff)),
    brt(BRT.END_CELL_STYLE_XFS),
    brt(BRT.BEGIN_CELL_XFS, u32(xfFormats.length)),
    ...xfFormats.map(format => xf(format, 0)),
    brt(BRT.END_CELL_XFS),
  ]);
};

export const richString = (
  text: string,
  { runs = [] as Array<[number, number]>, phonetic = false } = {}
): number[] => [
  (runs.length > 0 ? 1 : 0) | (phonetic ? 2 : 0),
  ...wide(text),
  ...(runs.length > 0
    ? [...u32(runs.length), ...runs.flatMap(([at, font]) => [...u16(at), ...u16(font)])]
    : []),
  ...(phonetic ? [...wide('フリガナ'), ...u32(0), ...u16(0), ...u16(0)] : []),
];

export const sstBin = (items: number[][]): Uint8Array =>
  concat([
    brt(BRT.BEGIN_SST, u32(items.length), u32(items.length)),
    ...items.map(item => brt(BRT.SST_ITEM, item)),
  ]);

const RELATIONSHIP = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

export const relationshipsXml = (
  relationships: Array<[id: string, kind: string, target: string]>
) =>
  `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${relationships
    .map(
      ([id, kind, target]) =>
        `<Relationship Id="${id}" Type="${RELATIONSHIP}/${kind}" Target="${target}"/>`
    )
    .join('')}</Relationships>`;

export interface PackageSpec {
  sheets?: SheetSpec[];
  sheetParts?: Uint8Array[];
  workbook?: Uint8Array;
  relationships?: string | null;
  styles?: Uint8Array;
  strings?: Uint8Array;
  extra?: Record<string, Uint8Array | string>;
  level?: 0 | 6;
}

export const buildXlsb = ({
  sheets = [{ name: 'Sheet1' }],
  sheetParts = [sheetBin([])],
  workbook,
  relationships,
  styles,
  strings,
  extra = {},
  level = 0,
}: PackageSpec = {}): Uint8Array => {
  const named = sheets.map((sheet, index) => ({
    ...sheet,
    relationship: sheet.relationship ?? `rId${index + 1}`,
  }));
  const parts: Record<string, Uint8Array> = {
    '[Content_Types].xml': strToU8(
      '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="bin" ContentType="application/vnd.ms-excel.sheet.binary.macroEnabled.main"/></Types>'
    ),
    'xl/workbook.bin': workbook ?? workbookBin(named),
  };
  const xml =
    relationships === undefined
      ? relationshipsXml([
          ...sheetParts.map((_, index): [string, string, string] => [
            `rId${index + 1}`,
            'worksheet',
            `worksheets/sheet${index + 1}.bin`,
          ]),
          ['rIdStyles', 'styles', 'styles.bin'],
          ['rIdStrings', 'sharedStrings', 'sharedStrings.bin'],
        ])
      : relationships;
  if (xml !== null) parts['xl/_rels/workbook.bin.rels'] = strToU8(xml);
  sheetParts.forEach((part, index) => {
    parts[`xl/worksheets/sheet${index + 1}.bin`] = part;
  });
  if (styles) parts['xl/styles.bin'] = styles;
  if (strings) parts['xl/sharedStrings.bin'] = strings;
  for (const [path, content] of Object.entries(extra)) {
    parts[path] = typeof content === 'string' ? strToU8(content) : content;
  }
  return zipSync(parts, { level });
};

export const partsOf = (bytes: Uint8Array): Record<string, Uint8Array> => unzipSync(bytes);

export interface DecodedRecord {
  type: number;
  payload: Uint8Array;
}

export const decodeRecords = (bytes: Uint8Array): DecodedRecord[] => {
  const records: DecodedRecord[] = [];
  let offset = 0;
  while (offset < bytes.length) {
    let type = bytes[offset++];
    if (type & 0x80) type = (type & 0x7f) | (bytes[offset++] << 7);
    let size = 0;
    for (let shift = 0; ; shift += 7) {
      const byte = bytes[offset++];
      size |= (byte & 0x7f) << shift;
      if (!(byte & 0x80)) break;
    }
    records.push({ type, payload: bytes.subarray(offset, offset + size) });
    offset += size;
  }
  if (offset !== bytes.length) throw new Error('records do not end at the end of the part');
  return records;
};

export const view = (payload: Uint8Array): DataView =>
  new DataView(payload.buffer, payload.byteOffset, payload.byteLength);

export const readWide = (payload: Uint8Array, at: number): string => {
  const count = view(payload).getUint32(at, true);
  return new TextDecoder('utf-16le').decode(payload.subarray(at + 4, at + 4 + count * 2));
};
