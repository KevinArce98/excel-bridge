export const RECORD = {
  BOF: 0x0809,
  EOF: 0x000a,
  CONTINUE: 0x003c,
  FILEPASS: 0x002f,
  CODEPAGE: 0x0042,
  DATEMODE: 0x0022,
  BOUNDSHEET: 0x0085,
  SST: 0x00fc,
  FORMAT: 0x041e,
  XF: 0x00e0,
  NUMBER: 0x0203,
  RK: 0x027e,
  MULRK: 0x00bd,
  LABELSST: 0x00fd,
  LABEL: 0x0204,
  RSTRING: 0x00d6,
  BOOLERR: 0x0205,
  FORMULA: 0x0006,
  STRING: 0x0207,
  BLANK: 0x0201,
  MULBLANK: 0x00be,
  ROW: 0x0208,
  COLINFO: 0x007d,
  MERGEDCELLS: 0x00e5,
  WINDOW2: 0x023e,
  PANE: 0x0041,
  DIMENSIONS: 0x0200,
} as const;

export const BIFF8 = 0x0600;
export const BIFF5 = 0x0500;
export const GLOBALS = 0x0005;
export const WORKSHEET = 0x0010;
export const CHART = 0x0020;

export type Bytes = number[] | Uint8Array;

export const u8 = (value: number): number[] => [value & 0xff];
export const u16 = (value: number): number[] => [value & 0xff, (value >>> 8) & 0xff];
export const u32 = (value: number): number[] => [...u16(value & 0xffff), ...u16(value >>> 16)];
export const f64 = (value: number): number[] => {
  const view = new DataView(new ArrayBuffer(8));
  view.setFloat64(0, value, true);
  return [...new Uint8Array(view.buffer)];
};

export const concat = (parts: Bytes[]): Uint8Array => {
  const output = new Uint8Array(parts.reduce((total, part) => total + part.length, 0));
  let offset = 0;
  for (const part of parts) {
    output.set(part, offset);
    offset += part.length;
  }
  return output;
};

export const record = (type: number, ...payload: Bytes[]): Uint8Array => {
  const body = concat(payload);
  return concat([u16(type), u16(body.length), body]);
};

export const characters = (text: string, wide: boolean): number[] =>
  [...text].flatMap(character => {
    const units = [...Array(character.length).keys()].map(index => character.charCodeAt(index));
    return units.flatMap(unit => (wide ? u16(unit) : u8(unit)));
  });

export const isWide = (text: string): boolean =>
  [...text].some(character => character.charCodeAt(0) > 0xff || character.length > 1);

export const unicodeString = (
  text: string,
  lengthSize: 1 | 2 = 2,
  wide = isWide(text)
): number[] => [
  ...(lengthSize === 1 ? u8(text.length) : u16(text.length)),
  wide ? 1 : 0,
  ...characters(text, wide),
];

export const bof = (substream: number, version = BIFF8): Uint8Array =>
  record(RECORD.BOF, u16(version), u16(substream), u16(0x0dbb), u16(0x07cc), u32(0), u32(0x06));

export const eof = (): Uint8Array => record(RECORD.EOF);

const cellHeader = (row: number, column: number, xf: number): number[] => [
  ...u16(row),
  ...u16(column),
  ...u16(xf),
];

export const numberRecord = (row: number, column: number, value: number, xf = 15) =>
  record(RECORD.NUMBER, cellHeader(row, column, xf), f64(value));

export const rkInteger = (value: number, timesHundred = false): number =>
  ((value << 2) | 2 | (timesHundred ? 1 : 0)) >>> 0;

export const rkFloat = (value: number, timesHundred = false): number => {
  const view = new DataView(new ArrayBuffer(8));
  view.setFloat64(0, value, true);
  return ((view.getUint32(4, true) & 0xfffffffc) | (timesHundred ? 1 : 0)) >>> 0;
};

export const rkRecord = (row: number, column: number, rk: number, xf = 15) =>
  record(RECORD.RK, cellHeader(row, column, xf), u32(rk));

export const mulRkRecord = (row: number, firstColumn: number, cells: Array<[number, number]>) =>
  record(
    RECORD.MULRK,
    u16(row),
    u16(firstColumn),
    cells.flatMap(([xf, rk]) => [...u16(xf), ...u32(rk)]),
    u16(firstColumn + cells.length - 1)
  );

export const labelSstRecord = (row: number, column: number, index: number, xf = 15) =>
  record(RECORD.LABELSST, cellHeader(row, column, xf), u32(index));

export const labelRecord = (row: number, column: number, text: string, xf = 15, wide?: boolean) =>
  record(RECORD.LABEL, cellHeader(row, column, xf), unicodeString(text, 2, wide));

export const boolErrRecord = (
  row: number,
  column: number,
  value: number,
  isError: boolean,
  xf = 15
) => record(RECORD.BOOLERR, cellHeader(row, column, xf), [value, isError ? 1 : 0]);

export const formulaRecord = (row: number, column: number, result: Bytes, xf = 15) =>
  record(RECORD.FORMULA, cellHeader(row, column, xf), result, u16(0), u32(0), u16(3), [
    0x1e,
    ...u16(1),
  ]);

export const formulaResult = {
  number: (value: number) => f64(value),
  string: () => [0, 0, 0, 0, 0, 0, 0xff, 0xff],
  boolean: (value: boolean) => [1, 0, value ? 1 : 0, 0, 0, 0, 0xff, 0xff],
  error: (code: number) => [2, 0, code, 0, 0, 0, 0xff, 0xff],
  emptyString: () => [3, 0, 0, 0, 0, 0, 0xff, 0xff],
  unknown: () => [9, 0, 0, 0, 0, 0, 0xff, 0xff],
};

export const xfRecord = (numberFormat: number) =>
  record(RECORD.XF, u16(0), u16(numberFormat), u16(0x0001), new Array(14).fill(0));

export const formatRecord = (index: number, code: string) =>
  record(RECORD.FORMAT, u16(index), unicodeString(code));

export const styleXfs = (): Uint8Array[] => Array.from({ length: 16 }, () => xfRecord(0));

export const rowRecord = (
  row: number,
  { heightTwips = 300, flags = 0 }: { heightTwips?: number; flags?: number } = {}
) =>
  record(
    RECORD.ROW,
    u16(row),
    u16(0),
    u16(1),
    u16(heightTwips),
    u16(0),
    u16(0),
    u16(flags),
    u16(0x0f)
  );

export const colInfoRecord = (
  first: number,
  last: number,
  widthUnits: number,
  flags = 0,
  xf = 15
) => record(RECORD.COLINFO, u16(first), u16(last), u16(widthUnits), u16(xf), u16(flags), u16(0));

export const mergedCellsRecord = (ranges: Array<[number, number, number, number]>) =>
  record(
    RECORD.MERGEDCELLS,
    u16(ranges.length),
    ranges.flatMap(range => range.flatMap(u16))
  );

export const window2Record = (flags: number) =>
  record(RECORD.WINDOW2, u16(flags), u16(0), u16(0), u32(64), u16(0), u16(0), u32(0));

export const paneRecord = (columns: number, rows: number) =>
  record(RECORD.PANE, u16(columns), u16(rows), u16(rows), u16(columns), [3, 0]);

export interface SharedStringPart {
  text: string;
  wide?: boolean;
  runs?: number;
  phonetic?: Bytes;
}

export const richString = ({
  text,
  wide = isWide(text),
  runs = 0,
  phonetic,
}: SharedStringPart): {
  header: number[];
  body: number[];
  tail: number[];
} => ({
  header: [
    ...u16(text.length),
    (wide ? 1 : 0) | (runs ? 0x08 : 0) | (phonetic ? 0x04 : 0),
    ...(runs ? u16(runs) : []),
    ...(phonetic ? u32(phonetic.length) : []),
  ],
  body: characters(text, wide),
  tail: [...new Array(runs * 4).fill(7), ...(phonetic ?? [])],
});

export const sstPayload = (
  strings: Array<string | SharedStringPart>,
  uniqueCount = strings.length
) =>
  concat([
    u32(strings.length),
    u32(uniqueCount),
    ...strings.map(entry => {
      const { header, body, tail } = richString(
        typeof entry === 'string' ? { text: entry } : entry
      );
      return [...header, ...body, ...tail];
    }),
  ]);

export const sstRecords = (strings: Array<string | SharedStringPart>) => [
  record(RECORD.SST, sstPayload(strings)),
];

export const continued = (type: number, segments: Bytes[]): Uint8Array[] =>
  segments.map((segment, index) => record(index === 0 ? type : RECORD.CONTINUE, segment));

export interface SheetSpec {
  name: string;
  records?: Uint8Array[];
  visibility?: number;
  sheetType?: number;
  substream?: number;
  offset?: number;
  rawSubstream?: Uint8Array;
}

export interface WorkbookSpec {
  version?: number;
  globals?: Uint8Array[];
  sheets?: SheetSpec[];
  withoutEof?: boolean;
}

export const boundSheetRecord = (offset: number, sheet: SheetSpec) =>
  record(
    RECORD.BOUNDSHEET,
    u32(offset),
    [sheet.visibility ?? 0, sheet.sheetType ?? 0],
    unicodeString(sheet.name, 1)
  );

export const buildWorkbookStream = ({
  version = BIFF8,
  globals = [],
  sheets = [{ name: 'Sheet1', records: [] }],
  withoutEof = false,
}: WorkbookSpec = {}): Uint8Array => {
  const substreams = sheets.map(
    sheet =>
      sheet.rawSubstream ??
      concat([bof(sheet.substream ?? WORKSHEET, version), ...(sheet.records ?? []), eof()])
  );
  const head = concat([bof(GLOBALS, version), ...globals]);
  const boundSheetsLength = sheets.reduce(
    (total, sheet) => total + boundSheetRecord(0, sheet).length,
    0
  );
  const tail = withoutEof ? new Uint8Array(0) : eof();
  let offset = head.length + boundSheetsLength + tail.length;
  const boundSheets = sheets.map((sheet, index) => {
    const at = sheet.offset ?? offset;
    offset += substreams[index].length;
    return boundSheetRecord(at, sheet);
  });
  return concat([head, ...boundSheets, tail, ...substreams]);
};

export interface CompoundEntry {
  name: string;
  bytes?: Uint8Array;
  children?: CompoundEntry[];
  type?: number;
}

export interface CompoundOptions {
  version?: 3 | 4;
  headerFatSlots?: number;
  siblings?: 'left' | 'right';
}

export interface CompoundFile {
  bytes: Uint8Array;
  sectorSize: number;
  fatSectors: number[];
  difatSectors: number[];
  miniFatStart: number;
  directoryStart: number;
  streamStarts: Record<string, number>;
  sectorOffset: (id: number) => number;
  fatEntryOffset: (index: number) => number;
}

const END_OF_CHAIN = 0xfffffffe;
const FREE = 0xffffffff;
const FAT_SECTOR = 0xfffffffd;
const DIFAT_SECTOR = 0xfffffffc;
const NO_STREAM = 0xffffffff;

export const buildCompoundFile = (
  entries: CompoundEntry[],
  { version = 3, headerFatSlots = 109, siblings = 'right' }: CompoundOptions = {}
): CompoundFile => {
  const sectorSize = version === 4 ? 4096 : 512;
  const perSector = sectorSize / 4;
  const sectors: Uint8Array[] = [];
  const fat: number[] = [];
  const allocate = (data: Uint8Array): number => {
    if (data.length === 0) return END_OF_CHAIN;
    const first = sectors.length;
    for (let offset = 0; offset < data.length; offset += sectorSize) {
      const sector = new Uint8Array(sectorSize);
      sector.set(data.subarray(offset, offset + sectorSize));
      sectors.push(sector);
      fat.push(sectors.length);
    }
    fat[fat.length - 1] = END_OF_CHAIN;
    return first;
  };

  const flat: Array<
    CompoundEntry & { left: number; right: number; child: number; start: number; size: number }
  > = [
    {
      name: 'Root Entry',
      type: 5,
      left: NO_STREAM,
      right: NO_STREAM,
      child: NO_STREAM,
      start: END_OF_CHAIN,
      size: 0,
    },
  ];
  const place = (level: CompoundEntry[]): number => {
    const indexes = level.map(entry => {
      flat.push({
        ...entry,
        left: NO_STREAM,
        right: NO_STREAM,
        child: NO_STREAM,
        start: 0,
        size: 0,
      });
      return flat.length - 1;
    });
    level.forEach((entry, position) => {
      const node = flat[indexes[position]];
      if (position + 1 < indexes.length) node[siblings] = indexes[position + 1];
      if (entry.children) node.child = place(entry.children);
    });
    return indexes.length > 0 ? indexes[0] : NO_STREAM;
  };
  flat[0].child = place(entries);

  const streamStarts: Record<string, number> = {};
  const miniParts: Uint8Array[] = [];
  const miniFat: number[] = [];
  for (const node of flat.slice(1)) {
    if (!node.bytes) continue;
    node.size = node.bytes.length;
    if (node.bytes.length >= 4096) {
      node.start = allocate(node.bytes);
    } else {
      const first = miniFat.length;
      const count = Math.max(1, Math.ceil(node.bytes.length / 64));
      for (let index = 0; index < count; index++) miniFat.push(first + index + 1);
      miniFat[miniFat.length - 1] = END_OF_CHAIN;
      const padded = new Uint8Array(count * 64);
      padded.set(node.bytes);
      miniParts.push(padded);
      node.start = node.bytes.length === 0 ? END_OF_CHAIN : first;
    }
    streamStarts[node.name] = node.start;
  }
  const miniStream = concat(miniParts);
  flat[0].start = allocate(miniStream);
  flat[0].size = miniStream.length;
  const miniFatStart = allocate(concat(miniFat.map(u32)));

  const directory = new Uint8Array(Math.ceil(flat.length / (sectorSize / 128)) * sectorSize);
  flat.forEach((node, index) => {
    const offset = index * 128;
    const name = node.name.slice(0, 31);
    for (let at = 0; at < name.length; at++)
      directory.set(u16(name.charCodeAt(at)), offset + at * 2);
    directory.set(u16((name.length + 1) * 2), offset + 0x40);
    directory[offset + 0x42] = node.type ?? (node.children ? 1 : 2);
    directory[offset + 0x43] = 1;
    directory.set(u32(node.left), offset + 0x44);
    directory.set(u32(node.right), offset + 0x48);
    directory.set(u32(node.child), offset + 0x4c);
    directory.set(u32(node.start), offset + 0x74);
    directory.set(u32(node.size), offset + 0x78);
  });
  for (let index = flat.length; index < directory.length / 128; index++) {
    directory.set(u32(NO_STREAM), index * 128 + 0x44);
    directory.set(u32(NO_STREAM), index * 128 + 0x48);
    directory.set(u32(NO_STREAM), index * 128 + 0x4c);
  }
  const directoryStart = allocate(directory);

  let fatCount = 0;
  let difatCount = 0;
  for (;;) {
    const total = sectors.length + fatCount + difatCount;
    const neededFat = Math.ceil(total / perSector);
    const neededDifat = Math.max(0, Math.ceil((neededFat - headerFatSlots) / (perSector - 1)));
    if (neededFat === fatCount && neededDifat === difatCount) break;
    fatCount = neededFat;
    difatCount = neededDifat;
  }
  const fatSectors = Array.from({ length: fatCount }, (_, index) => sectors.length + index);
  const difatSectors = Array.from(
    { length: difatCount },
    (_, index) => sectors.length + fatCount + index
  );
  fatSectors.forEach(id => (fat[id] = FAT_SECTOR));
  difatSectors.forEach(id => (fat[id] = DIFAT_SECTOR));
  const fatBytes = new Uint8Array(fatCount * sectorSize).fill(0xff);
  fat.forEach((entry, index) => fatBytes.set(u32(entry ?? FREE), index * 4));
  for (let index = 0; index < fatCount; index++) {
    sectors.push(fatBytes.slice(index * sectorSize, (index + 1) * sectorSize));
  }
  const overflow = fatSectors.slice(headerFatSlots);
  difatSectors.forEach((id, index) => {
    const sector = new Uint8Array(sectorSize).fill(0xff);
    overflow
      .slice(index * (perSector - 1), (index + 1) * (perSector - 1))
      .forEach((fatId, slot) => {
        sector.set(u32(fatId), slot * 4);
      });
    sector.set(
      u32(index + 1 < difatSectors.length ? difatSectors[index + 1] : END_OF_CHAIN),
      sectorSize - 4
    );
    sectors.push(sector);
  });

  const header = new Uint8Array(sectorSize);
  header.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
  header.set(u16(0x3e), 0x18);
  header.set(u16(version), 0x1a);
  header.set(u16(0xfffe), 0x1c);
  header.set(u16(version === 4 ? 12 : 9), 0x1e);
  header.set(u16(6), 0x20);
  header.set(u32(version === 4 ? Math.ceil(directory.length / sectorSize) : 0), 0x28);
  header.set(u32(fatCount), 0x2c);
  header.set(u32(directoryStart), 0x30);
  header.set(u32(4096), 0x38);
  header.set(u32(miniFatStart), 0x3c);
  header.set(u32(miniFat.length === 0 ? 0 : Math.ceil((miniFat.length * 4) / sectorSize)), 0x40);
  header.set(u32(difatSectors.length > 0 ? difatSectors[0] : END_OF_CHAIN), 0x44);
  header.set(u32(difatSectors.length), 0x48);
  for (let slot = 0; slot < 109; slot++) {
    header.set(
      u32(slot < Math.min(headerFatSlots, fatCount) ? fatSectors[slot] : FREE),
      0x4c + slot * 4
    );
  }

  const bytes = concat([header, ...sectors]);
  const sectorOffset = (id: number) => (id + 1) * sectorSize;
  return {
    bytes,
    sectorSize,
    fatSectors,
    difatSectors,
    miniFatStart,
    directoryStart,
    streamStarts,
    sectorOffset,
    fatEntryOffset: index =>
      sectorOffset(fatSectors[Math.floor(index / perSector)]) + (index % perSector) * 4,
  };
};

export const buildXls = (spec: WorkbookSpec = {}, options?: CompoundOptions): Uint8Array =>
  buildCompoundFile([{ name: 'Workbook', bytes: buildWorkbookStream(spec) }], options).bytes;

export const writeUint32 = (bytes: Uint8Array, offset: number, value: number): void => {
  bytes.set(u32(value), offset);
};

export const FORMULA_RECORD = {
  NAME: 0x0018,
  SUPBOOK: 0x01ae,
  EXTERNNAME: 0x0023,
  EXTERNSHEET: 0x0017,
  SHRFMLA: 0x04bc,
  ARRAY: 0x0221,
  TABLE: 0x0236,
} as const;

export const CLASS = { reference: 0x00, value: 0x20, array: 0x40 } as const;

export interface CellOptions {
  rowAbsolute?: boolean;
  columnAbsolute?: boolean;
}

const locationField = (column: number, { rowAbsolute, columnAbsolute }: CellOptions) =>
  u16((column & 0x3fff) | (columnAbsolute ? 0 : 0x4000) | (rowAbsolute ? 0 : 0x8000));

export const ptg = {
  add: () => [0x03],
  sub: () => [0x04],
  mul: () => [0x05],
  div: () => [0x06],
  power: () => [0x07],
  concat: () => [0x08],
  lt: () => [0x09],
  le: () => [0x0a],
  eq: () => [0x0b],
  ge: () => [0x0c],
  gt: () => [0x0d],
  ne: () => [0x0e],
  isect: () => [0x0f],
  union: () => [0x10],
  range: () => [0x11],
  uplus: () => [0x12],
  uminus: () => [0x13],
  percent: () => [0x14],
  paren: () => [0x15],
  missing: () => [0x16],
  str: (text: string, wide = isWide(text)) => [0x17, ...unicodeString(text, 1, wide)],
  attr: (kind: number, data = 0, tail: number[] = []) => [0x19, kind, ...u16(data), ...tail],
  space: (type: number, count: number) => [0x19, 0x40, type, count],
  err: (code: number) => [0x1c, code],
  bool: (value: boolean) => [0x1d, value ? 1 : 0],
  int: (value: number) => [0x1e, ...u16(value)],
  num: (value: number) => [0x1f, ...f64(value)],
  array: (cls: number = CLASS.array) => [0x20 + cls, 0, 0, 0, 0, 0, 0, 0],
  func: (index: number, cls: number = CLASS.value) => [0x21 + cls, ...u16(index)],
  funcVar: (index: number, count: number, cls: number = CLASS.value) => [
    0x22 + cls,
    count,
    ...u16(index),
  ],
  name: (index: number, cls: number = CLASS.reference) => [0x23 + cls, ...u16(index), 0, 0],
  ref: (row: number, column: number, options: CellOptions = {}, cls: number = CLASS.reference) => [
    0x24 + cls,
    ...u16(row),
    ...locationField(column, options),
  ],
  area: (
    [firstRow, lastRow, firstColumn, lastColumn]: [number, number, number, number],
    options: CellOptions = {},
    cls: number = CLASS.reference
  ) => [
    0x25 + cls,
    ...u16(firstRow),
    ...u16(lastRow),
    ...locationField(firstColumn, options),
    ...locationField(lastColumn, options),
  ],
  memArea: (size: number) => [0x26, 0, 0, 0, 0, ...u16(size)],
  memErr: (size: number) => [0x27, 0, 0, 0, 0, ...u16(size)],
  memNoMem: (size: number) => [0x28, 0, 0, 0, 0, ...u16(size)],
  memFunc: (size: number) => [0x29, ...u16(size)],
  refErr: () => [0x2a, 0, 0, 0, 0],
  areaErr: () => [0x2b, 0, 0, 0, 0, 0, 0, 0, 0],
  refN: (rowOffset: number, columnOffset: number, options: CellOptions = {}) => [
    0x2c,
    ...u16(rowOffset),
    ...locationField(columnOffset & 0xff, options),
  ],
  areaN: (
    [firstRow, lastRow, firstColumn, lastColumn]: [number, number, number, number],
    options: CellOptions = {}
  ) => [
    0x2d,
    ...u16(firstRow),
    ...u16(lastRow),
    ...locationField(firstColumn & 0xff, options),
    ...locationField(lastColumn & 0xff, options),
  ],
  memAreaN: (size: number) => [0x2e, ...u16(size)],
  memNoMemN: (size: number) => [0x2f, ...u16(size)],
  nameX: (ixti: number, index: number, cls: number = CLASS.reference) => [
    0x39 + cls,
    ...u16(ixti),
    ...u16(index),
    0,
    0,
  ],
  ref3d: (ixti: number, row: number, column: number, options: CellOptions = {}) => [
    0x3a,
    ...u16(ixti),
    ...u16(row),
    ...locationField(column, options),
  ],
  area3d: (
    ixti: number,
    [firstRow, lastRow, firstColumn, lastColumn]: [number, number, number, number],
    options: CellOptions = {}
  ) => [
    0x3b,
    ...u16(ixti),
    ...u16(firstRow),
    ...u16(lastRow),
    ...locationField(firstColumn, options),
    ...locationField(lastColumn, options),
  ],
  refErr3d: (ixti: number) => [0x3c, ...u16(ixti), 0, 0, 0, 0],
  areaErr3d: (ixti: number) => [0x3d, ...u16(ixti), 0, 0, 0, 0, 0, 0, 0, 0],
  exp: (row: number, column: number) => [0x01, ...u16(row), ...u16(column)],
};

export type ArrayItem = number | string | boolean | { error: number } | null;

export const arrayData = (rows: ArrayItem[][]): number[] => [
  rows[0].length - 1,
  ...u16(rows.length - 1),
  ...rows.flat().flatMap(item => {
    if (item === null) return [0x00, 0, 0, 0, 0, 0, 0, 0, 0];
    if (typeof item === 'number') return [0x01, ...f64(item)];
    if (typeof item === 'string') return [0x02, ...unicodeString(item)];
    if (typeof item === 'boolean') return [0x04, item ? 1 : 0, 0, 0, 0, 0, 0, 0, 0];
    return [0x10, item.error, 0, 0, 0, 0, 0, 0, 0];
  }),
];

export const tokenFormulaRecord = (
  row: number,
  column: number,
  tokens: Bytes,
  {
    result = formulaResult.number(0),
    extra = [],
    xf = 15,
    flags = 0,
  }: {
    result?: Bytes;
    extra?: Bytes;
    xf?: number;
    flags?: number;
  } = {}
) =>
  record(
    RECORD.FORMULA,
    u16(row),
    u16(column),
    u16(xf),
    result,
    u16(flags),
    u32(0),
    u16(tokens.length),
    tokens,
    extra
  );

export const sharedFormulaRecord = (
  [firstRow, lastRow, firstColumn, lastColumn]: [number, number, number, number],
  tokens: Bytes,
  extra: Bytes = []
) =>
  record(
    FORMULA_RECORD.SHRFMLA,
    u16(firstRow),
    u16(lastRow),
    [firstColumn, lastColumn, 0, 1],
    u16(tokens.length),
    tokens,
    extra
  );

export const arrayFormulaRecord = (
  [firstRow, lastRow, firstColumn, lastColumn]: [number, number, number, number],
  tokens: Bytes,
  extra: Bytes = []
) =>
  record(
    FORMULA_RECORD.ARRAY,
    u16(firstRow),
    u16(lastRow),
    [firstColumn, lastColumn],
    u16(0),
    u32(0),
    u16(tokens.length),
    tokens,
    extra
  );

export const selfBookRecord = (sheetCount: number) =>
  record(FORMULA_RECORD.SUPBOOK, u16(sheetCount), u16(0x0401));

export const addInBookRecord = () => record(FORMULA_RECORD.SUPBOOK, u16(1), u16(0x3a01));

export const externalBookRecord = (path: string, sheetNames: string[]) =>
  record(
    FORMULA_RECORD.SUPBOOK,
    u16(sheetNames.length),
    u16(path.length),
    [0],
    characters(path, false),
    ...sheetNames.map(name => unicodeString(name))
  );

export const externalNameRecord = (name: string) =>
  record(FORMULA_RECORD.EXTERNNAME, u16(0), u32(0), unicodeString(name, 1), u16(0));

export const externalSheetRecord = (references: Array<[number, number, number]>) =>
  record(
    FORMULA_RECORD.EXTERNSHEET,
    u16(references.length),
    references.flatMap(reference => reference.flatMap(u16))
  );

export const nameRecord = (
  name: string,
  tokens: Bytes = [],
  { builtIn = false, sheet = 0, hidden = false } = {}
) =>
  record(
    FORMULA_RECORD.NAME,
    u16((hidden ? 0x01 : 0) | (builtIn ? 0x20 : 0)),
    [0, name.length],
    u16(tokens.length),
    u16(0),
    u16(sheet),
    [0, 0, 0, 0],
    [isWide(name) ? 1 : 0],
    characters(name, isWide(name)),
    tokens
  );

export interface StreamRecord {
  type: number;
  offset: number;
  data: Uint8Array;
}

export const streamRecords = (stream: Uint8Array): StreamRecord[] => {
  const records: StreamRecord[] = [];
  for (let offset = 0; offset + 4 <= stream.length;) {
    const type = stream[offset] | (stream[offset + 1] << 8);
    const size = stream[offset + 2] | (stream[offset + 3] << 8);
    records.push({ type, offset, data: stream.subarray(offset + 4, offset + 4 + size) });
    offset += 4 + size;
  }
  return records;
};

export const readU16 = (data: Uint8Array, at: number): number => data[at] | (data[at + 1] << 8);

export const readU32 = (data: Uint8Array, at: number): number =>
  (readU16(data, at) | (readU16(data, at + 2) << 16)) >>> 0;
