import { afterEach, describe, expect, it, vi } from 'vitest';
import { constants, crc32, deflateRawSync, inflateRawSync } from 'node:zlib';
import {
  ExcelReader,
  ExcelWriter,
  Workbook,
  createExcelFileBuffer,
  createExcelWorkbookStream,
  createOdsBuffer,
  createXlsbBuffer,
  detectSpreadsheetFormat,
  fillTemplate,
  image,
  parseExcel,
  patchWorkbook,
  readImages,
  streamSheetRows,
  streamToBuffer,
} from '../src';
import type { CellValue, ExcelBridgeError } from '../src';
import { chunksOf } from './helpers/local-zip';
import { makeRng } from './helpers/random-xml';
import { REL_NS, SPREADSHEET_NS } from './helpers/xlsx';

const LOCAL_HEADER = 0x04034b50;
const DIRECTORY_ENTRY = 0x02014b50;
const END_OF_DIRECTORY = 0x06054b50;
const ZIP64_END_RECORD = 0x06064b50;
const ZIP64_LOCATOR = 0x07064b50;
const ZIP64_MARKER = 0xffffffff;
const UTF8_NAME_FLAG = 0x0800;
const STORED = 0;
const DEFLATED = 8;
const OFFICE_REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const SHEET_PATH = 'xl/worksheets/sheet1.xml';
const STRINGS_PATH = 'xl/sharedStrings.xml';

const PNG = Uint8Array.from([
  0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13, 0x49, 0x48, 0x44, 0x52, 0, 0, 0, 40,
  0, 0, 0, 30, 8, 2, 0, 0, 0, 0, 0, 0, 0,
]);

const utf8 = (text: string): Uint8Array => Uint8Array.from(Buffer.from(text, 'utf8'));
const plain = (bytes: Uint8Array): Uint8Array => Uint8Array.from(bytes);

interface WrittenEntry {
  name: string;
  flags: number;
  method: number;
  year: number;
  content: Uint8Array;
  compressedSize: number;
}

const strictEntriesOf = (archive: Uint8Array): WrittenEntry[] => {
  const view = Buffer.from(archive.buffer, archive.byteOffset, archive.length);
  const end = archive.length - 22;
  expect(view.readUInt32LE(end)).toBe(END_OF_DIRECTORY);
  const count = view.readUInt16LE(end + 10);
  const directoryStart = view.readUInt32LE(end + 16);
  expect(directoryStart + view.readUInt32LE(end + 12)).toBe(end);

  const entries: WrittenEntry[] = [];
  let expectedOffset = 0;
  let at = directoryStart;
  while (entries.length < count) {
    expect(view.readUInt32LE(at)).toBe(DIRECTORY_ENTRY);
    const nameEnd = at + 46 + view.readUInt16LE(at + 28);
    const local = view.readUInt32LE(at + 42);
    const compressedSize = view.readUInt32LE(at + 20);
    const nameBytes = view.subarray(at + 46, nameEnd);
    const start = local + 30 + nameBytes.length;
    const data = view.subarray(start, start + compressedSize);
    const method = view.readUInt16LE(at + 10);
    const flags = view.readUInt16LE(at + 8);

    expect(local).toBe(expectedOffset);
    expect(view.readUInt32LE(local)).toBe(LOCAL_HEADER);
    expect(view.subarray(local + 4, local + 30)).toEqual(view.subarray(at + 6, at + 32));
    expect(view.subarray(local + 30, start)).toEqual(nameBytes);

    const inflated =
      method === DEFLATED
        ? (inflateRawSync(data, { info: true }) as unknown as {
            buffer: Buffer;
            engine: { bytesWritten: number };
          })
        : { buffer: data, engine: { bytesWritten: data.length } };
    expect(inflated.engine.bytesWritten).toBe(compressedSize);
    expect(inflated.buffer.length).toBe(view.readUInt32LE(at + 24));
    expect(view.readUInt32LE(at + 16)).toBe(crc32(inflated.buffer));

    entries.push({
      name: nameBytes.toString('utf8'),
      flags,
      method,
      year: 1980 + (view.readUInt16LE(at + 14) >>> 9),
      content: plain(inflated.buffer),
      compressedSize,
    });
    expectedOffset = start + compressedSize;
    at = nameEnd;
  }
  expect(expectedOffset).toBe(directoryStart);
  expect(at).toBe(end);
  return entries;
};

interface ForgedEntry {
  name: string | Uint8Array;
  content: Uint8Array;
  method?: number;
  flags?: number;
  raw?: Uint8Array;
  declaredSize?: number;
}

interface ArchiveOptions {
  zip64?: boolean;
  comment?: Uint8Array;
  trailing?: Uint8Array;
  count?: number;
}

const u16 = (value: number): number[] => [value & 0xff, (value >>> 8) & 0xff];
const u32 = (value: number): number[] => [...u16(value), ...u16(value >>> 16)];
const u64 = (value: number): number[] => [...u32(value % 2 ** 32), ...u32(value / 2 ** 32)];

const buildArchive = (entries: ForgedEntry[], options: ArchiveOptions = {}): Uint8Array => {
  const { zip64 = false, comment = new Uint8Array(0), trailing = new Uint8Array(0) } = options;
  const narrow = (value: number): number[] => u32(zip64 ? ZIP64_MARKER : value);
  const parts: Uint8Array[] = [];
  const directory: Uint8Array[] = [];
  let offset = 0;
  const append = (bytes: ArrayLike<number>): void => {
    parts.push(Uint8Array.from(bytes));
    offset += bytes.length;
  };

  for (const { name, content, method = DEFLATED, flags = UTF8_NAME_FLAG, ...forged } of entries) {
    const nameBytes = typeof name === 'string' ? utf8(name) : name;
    const raw = forged.raw ?? (method === DEFLATED ? deflateRawSync(content) : content);
    const size = forged.declaredSize ?? content.length;
    const start = offset;
    const format = [...u16(flags), ...u16(method), ...u32(0x21_0000), ...u32(crc32(content))];
    append([
      ...u32(LOCAL_HEADER),
      ...u16(20),
      ...format,
      ...u32(raw.length),
      ...u32(size),
      ...u16(nameBytes.length),
      ...u16(0),
      ...nameBytes,
    ]);
    append(raw);
    const extra = zip64
      ? [...u16(1), ...u16(24), ...u64(size), ...u64(raw.length), ...u64(start)]
      : [];
    directory.push(
      Uint8Array.from([
        ...u32(DIRECTORY_ENTRY),
        ...u16(20),
        ...u16(20),
        ...format,
        ...narrow(raw.length),
        ...narrow(size),
        ...u16(nameBytes.length),
        ...u16(extra.length),
        ...u16(0),
        ...u16(0),
        ...u16(0),
        ...u32(0),
        ...narrow(start),
        ...nameBytes,
        ...extra,
      ])
    );
  }

  const directoryStart = offset;
  directory.forEach(append);
  const directorySize = offset - directoryStart;
  const count = options.count ?? entries.length;
  if (zip64) {
    const recordStart = offset;
    append([
      ...u32(ZIP64_END_RECORD),
      ...u64(44),
      ...u16(45),
      ...u16(45),
      ...u32(0),
      ...u32(0),
      ...u64(count),
      ...u64(count),
      ...u64(directorySize),
      ...u64(directoryStart),
    ]);
    append([...u32(ZIP64_LOCATOR), ...u32(0), ...u64(recordStart), ...u32(1)]);
  }
  const shortCount = u16(zip64 ? 0xffff : count);
  append([
    ...u32(END_OF_DIRECTORY),
    ...u16(0),
    ...u16(0),
    ...shortCount,
    ...shortCount,
    ...narrow(directorySize),
    ...narrow(directoryStart),
    ...u16(comment.length),
  ]);
  append(comment);
  append(trailing);
  return plain(Buffer.concat(parts));
};

const sheetXml = (rows: string): Uint8Array =>
  utf8(`<worksheet xmlns="${SPREADSHEET_NS}"><sheetData>${rows}</sheetData></worksheet>`);

const numberRows = (count: number): string =>
  Array.from({ length: count }, (_, row) => `<row><c><v>${row % 10}</v></c></row>`).join('');

const FIRST_STRING = `<sst xmlns="${SPREADSHEET_NS}"><si><t>north</t></si>`;
const SHARED_STRINGS = utf8(`${FIRST_STRING}<si><t>south</t></si></sst>`);
const TEXT_SHEET = sheetXml(
  '<row><c t="s"><v>0</v></c><c t="s"><v>1</v></c></row><row><c><v>7</v></c></row>'
);

const bookEntries = (
  overrides: Record<string, Partial<ForgedEntry>> = {},
  sheetTarget = 'worksheets/sheet1.xml'
): ForgedEntry[] => {
  const parts: Record<string, Uint8Array> = {
    '[Content_Types].xml': utf8('<Types/>'),
    '_rels/.rels': utf8(`<Relationships xmlns="${REL_NS}"/>`),
    'xl/workbook.xml': utf8(
      `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets><sheet name="S" sheetId="9" r:id="rId1"/></sheets></workbook>`
    ),
    'xl/_rels/workbook.xml.rels': utf8(
      `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/worksheet" Target="${sheetTarget}"/><Relationship Id="rId2" Type="${OFFICE_REL_NS}/sharedStrings" Target="sharedStrings.xml"/></Relationships>`
    ),
    [STRINGS_PATH]: SHARED_STRINGS,
    [SHEET_PATH]: TEXT_SHEET,
  };
  return Object.entries(parts).map(([name, content]) => ({ name, content, ...overrides[name] }));
};

const EXPECTED_ROWS = [['north', 'south'], [7]];

const bufferedRows = (bytes: Uint8Array): CellValue[][] =>
  parseExcel(bytes).sheets[0].data.map(row => row.map(cell => cell.value));

const streamedRows = async (
  input: Parameters<typeof streamSheetRows>[0],
  options?: Parameters<typeof streamSheetRows>[1]
): Promise<CellValue[][]> => {
  const rows: CellValue[][] = [];
  for await (const row of streamSheetRows(input, options)) {
    rows.push(row.cells.map(cell => cell.value));
  }
  return rows;
};

const failureOf = (action: () => unknown): ExcelBridgeError => {
  try {
    action();
  } catch (error) {
    return error as ExcelBridgeError;
  }
  throw new Error('did not throw');
};

const STREAM_INPUTS: Array<[string, (bytes: Uint8Array) => Parameters<typeof streamSheetRows>[0]]> =
  [
    ['bytes', bytes => bytes],
    ['a Blob', bytes => new Blob([bytes as BlobPart])],
    ['a one-way stream', bytes => chunksOf(bytes, bytes.length)],
  ];

const table = Array.from({ length: 400 }, (_, row): CellValue[] => [
  `customer ${row % 37}`,
  row * 1.5,
  row % 2 === 0,
  `note ${row}`,
]);

const imageSheet = () => ({ data: [['a']] as CellValue[][], images: [image(PNG, 'B1')] });

const template = (): Uint8Array => createExcelFileBuffer([['{{name}}'], ...table]);

const SYNCHRONOUS_WRITERS: Array<[string, () => Uint8Array]> = [
  ['ExcelWriter', () => new ExcelWriter().createWorkbookBuffer([{ data: table }])],
  ['Workbook', () => Workbook.fromBuffer(createExcelFileBuffer(table)).toBuffer()],
  ['fillTemplate', () => fillTemplate(template(), { name: 'Ana' })],
  [
    'patchWorkbook',
    () => patchWorkbook(template(), [{ sheet: 'Sheet1', cell: 'A1', value: 'Ana' }]),
  ],
  ['createOdsBuffer', () => createOdsBuffer([{ data: table }])],
  ['createXlsbBuffer', () => createXlsbBuffer([{ data: table }])],
];

afterEach(() => {
  vi.useRealTimers();
  vi.unstubAllGlobals();
});

describe('archives from the synchronous writers', () => {
  it.each(SYNCHRONOUS_WRITERS)(
    '%s records sizes and CRC-32 values that node:zlib confirms',
    (_, write) => {
      expect(strictEntriesOf(write()).length).toBeGreaterThan(3);
    }
  );

  it.each(SYNCHRONOUS_WRITERS)('%s compresses about as well as zlib', (_, write) => {
    const entries = strictEntriesOf(write()).filter(({ method }) => method === DEFLATED);
    const written = entries.reduce((total, entry) => total + entry.compressedSize, 0);
    const reference = entries.reduce(
      (total, { content }) => total + deflateRawSync(content, { level: 6 }).length,
      0
    );

    expect(entries.length).toBeGreaterThan(3);
    expect(written).toBeLessThan(reference * 1.15);
  });

  it.each<[string, (rows: CellValue[][]) => Uint8Array]>([
    ['.xlsx', rows => createExcelFileBuffer(rows)],
    ['.xlsb', data => createXlsbBuffer([{ data }])],
    ['.ods', data => createOdsBuffer([{ data }])],
  ])('compresses free text and booleans in %s within 8%% of zlib', (_, write) => {
    const rng = makeRng(7);
    const words = 'the customer asked whether this order ships before friday or next month'.split(
      ' '
    );
    const rows = Array.from({ length: 3000 }, (): CellValue[] => [
      Array.from({ length: rng.int(6, 20) }, () => rng.pick(words)).join(' '),
      rng.chance(0.5),
    ]);
    const entries = strictEntriesOf(write(rows)).filter(({ content }) => content.length > 10_000);

    expect(entries.length).toBeGreaterThan(0);
    for (const { content, compressedSize } of entries) {
      expect(compressedSize).toBeLessThan(deflateRawSync(content, { level: 6 }).length * 1.08);
    }
  });

  it('stores images and deflates every XML part', () => {
    const entries = strictEntriesOf(new ExcelWriter().createWorkbookBuffer([imageSheet()]));
    const methods = Object.fromEntries(entries.map(({ name, method }) => [name, method]));

    expect(methods['xl/media/image1.png']).toBe(STORED);
    expect(
      entries.filter(({ name, method }) => !name.endsWith('.png') && method !== DEFLATED)
    ).toEqual([]);
  });

  it('flags a non-ASCII part name as UTF-8 and keeps its bytes', () => {
    const name = 'xl/custom/señal 😀.bin';
    const archive = buildArchive([...bookEntries(), { name, content: PNG }]);
    const saved = strictEntriesOf(patchWorkbook(archive, [{ sheet: 'S', cell: 'A2', value: 8 }]));
    const part = saved.find(entry => entry.name === name);

    expect(part?.content).toEqual(PNG);
    expect((part?.flags ?? 0) & UTF8_NAME_FLAG).toBe(UTF8_NAME_FLAG);
  });

  it('keeps empty and incompressible parts within a few bytes of their size', () => {
    let state = 1;
    const noise = Uint8Array.from({ length: 100_000 }, () => {
      state = Math.imul(state, 48_271) % 0x7fffffff;
      return state >>> 16;
    });
    const parts = [
      { name: 'xl/noise.bin', content: noise },
      { name: 'xl/empty.bin', content: new Uint8Array(0) },
    ];
    const saved = strictEntriesOf(
      patchWorkbook(buildArchive([...bookEntries(), ...parts]), [
        { sheet: 'S', cell: 'A2', value: 8 },
      ])
    ).slice(-2);

    expect(saved.map(({ content }) => content)).toEqual(parts.map(({ content }) => content));
    for (const { content, compressedSize } of saved) {
      expect(compressedSize).toBeLessThan(content.length + 100);
    }
  });

  it.each([
    [1970, 1980],
    [2150, 2107],
  ])('writes with the clock in %i, dating the parts %i', async (clock, written) => {
    vi.useFakeTimers({ toFake: ['Date'], now: new Date(clock, 5, 15) });
    const buffered = strictEntriesOf(createExcelFileBuffer([['a']]));
    const streamed = await streamToBuffer(createExcelWorkbookStream([{ rows: [['a']] }]));
    const streamedEntry = Buffer.from(streamed).indexOf(Uint8Array.from(u32(DIRECTORY_ENTRY)));

    expect(new Set(buffered.map(({ year }) => year))).toEqual(new Set([written]));
    expect(1980 + (Buffer.from(streamed).readUInt16LE(streamedEntry + 14) >>> 9)).toBe(written);
  });

  it('writes and reads text without TextEncoder and TextDecoder', () => {
    vi.stubGlobal('TextEncoder', undefined);
    vi.stubGlobal('TextDecoder', undefined);
    const rows = [['ñandú 😀 100% <&>', 'lone \ud800 surrogate'], [7]];
    const read = bufferedRows(createExcelFileBuffer(rows));

    expect(read[0]).toEqual(['ñandú 😀 100% <&>', 'lone \ufffd surrogate']);
    expect(read[1][0]).toBe(7);
  });
});

describe('ZIP directories', () => {
  const LONGEST_COMMENT = new Uint8Array(65_535).fill(0x20);

  it.each<[string, ArchiveOptions]>([
    ['a ZIP64 directory', { zip64: true }],
    ['an archive comment of 65,535 bytes', { comment: LONGEST_COMMENT }],
    ['a ZIP64 directory and a long comment', { zip64: true, comment: LONGEST_COMMENT }],
    ['bytes after the archive', { trailing: new Uint8Array(100) }],
  ])('parseExcel reads %s', (_, options) => {
    expect(bufferedRows(buildArchive(bookEntries(), options))).toEqual(EXPECTED_ROWS);
  });

  it.each<[string, ArchiveOptions]>([
    ['a ZIP64 directory', { zip64: true }],
    ['an archive comment of 65,535 bytes', { comment: LONGEST_COMMENT }],
    ['bytes after the archive', { trailing: new Uint8Array(100) }],
    ['an end record that counts 0 parts', { count: 0 }],
    ['an end record that counts too many parts', { count: 99 }],
  ])('streamSheetRows reads %s', async (_, options) => {
    const bytes = buildArchive(bookEntries(), options);

    expect(await streamedRows(bytes)).toEqual(EXPECTED_ROWS);
    expect(await streamedRows(new Blob([bytes as BlobPart]))).toEqual(EXPECTED_ROWS);
  });

  it('reads the last part of a repeated name', async () => {
    const stale = { name: SHEET_PATH, content: sheetXml('<row><c><v>1</v></c></row>') };
    const bytes = buildArchive([stale, ...bookEntries()]);

    expect(bufferedRows(bytes)).toEqual(EXPECTED_ROWS);
    expect(await streamedRows(bytes)).toEqual(EXPECTED_ROWS);
  });

  it('keeps parts named like object members', () => {
    const names = ['constructor', '__proto__'];
    const members = names.map(name => ({ name, content: PNG }));
    const saved = patchWorkbook(buildArchive([...bookEntries(), ...members]), [
      { sheet: 'S', cell: 'A2', value: 8 },
    ]);

    expect(
      strictEntriesOf(saved)
        .map(({ name }) => name)
        .slice(-2)
    ).toEqual(names);
  });
});

describe('part names without the UTF-8 flag', () => {
  const renamed = (nameBytes: Uint8Array): Uint8Array =>
    buildArchive(
      bookEntries({ [SHEET_PATH]: { name: nameBytes, flags: 0 } }, 'worksheets/año.xml')
    );
  const utf8Name = renamed(utf8('xl/worksheets/año.xml'));
  const latin1Name = renamed(plain(Buffer.from('xl/worksheets/año.xml', 'latin1')));

  it.each([
    ['UTF-8', utf8Name],
    ['Latin-1', latin1Name],
  ])('parseExcel finds a %s name', (_, bytes) => {
    expect(bufferedRows(bytes)).toEqual(EXPECTED_ROWS);
  });

  it.each([
    ['UTF-8', utf8Name],
    ['Latin-1', latin1Name],
  ])('streamSheetRows finds a %s name', async (_, bytes) => {
    for (const [, inputOf] of STREAM_INPUTS) {
      expect(await streamedRows(inputOf(bytes))).toEqual(EXPECTED_ROWS);
    }
  });
});

const literalBlock = (bytes: Uint8Array): Uint8Array => {
  const shortLengths = new Map([
    [0x31, 1],
    [0x30, 3],
    [0x0a, 8],
    [256, 8],
  ]);
  const lengths = Array.from(
    { length: 257 },
    (_, symbol) => shortLengths.get(symbol) ?? (symbol >= 0x20 && symbol < 0x80 ? 8 : 0)
  );
  const output = new Uint8Array(bytes.length + 400);
  let position = 0;
  const put = (bit: number): void => {
    output[position >> 3] |= bit << (position & 7);
    position++;
  };
  const putNumber = (value: number, count: number): void => {
    for (let bit = 0; bit < count; bit++) put((value >>> bit) & 1);
  };
  const putCode = (code: number, count: number): void => {
    for (let bit = count - 1; bit >= 0; bit--) put((code >>> bit) & 1);
  };
  const codes = new Map<number, number>();
  let code = 0;
  for (let length = 1; length <= 15; length++) {
    for (const symbol of lengths.keys()) if (lengths[symbol] === length) codes.set(symbol, code++);
    code <<= 1;
  }
  const lengthOrder = [16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15];

  putNumber(1, 1);
  putNumber(2, 2);
  putNumber(0, 5);
  putNumber(1, 5);
  putNumber(15, 4);
  for (const symbol of lengthOrder) putNumber(symbol < 16 ? 4 : 0, 3);
  for (const length of [...lengths, 1, 1]) putCode(length, 4);
  for (const symbol of [...bytes, 256]) putCode(codes.get(symbol) as number, lengths[symbol]);
  return output.slice(0, Math.ceil(position / 8));
};

describe('DEFLATE streams', () => {
  const longSheet = sheetXml(numberRows(20_000));
  const longRows = Array.from({ length: 20_000 }, (_, row) => [row % 10]);
  const onesSheet = sheetXml(
    Array.from({ length: 4000 }, () => `<row><c><v>${'1'.repeat(150)}</v></c></row>`).join('')
  );

  it.each([
    ['stored blocks', { level: 0 }],
    ['fixed Huffman blocks', { strategy: constants.Z_FIXED }],
    ['Huffman-only blocks', { strategy: constants.Z_HUFFMAN_ONLY }],
  ])('reads %s', async (_, options) => {
    const raw = deflateRawSync(longSheet, options);
    const bytes = buildArchive(bookEntries({ [SHEET_PATH]: { content: longSheet, raw } }));

    expect(bufferedRows(bytes)).toEqual(longRows);
    for (const [, inputOf] of STREAM_INPUTS) {
      expect(await streamedRows(inputOf(bytes))).toEqual(longRows);
    }
  });

  it.each(STREAM_INPUTS)(
    'streamSheetRows reads one block of 600,000 literals from %s',
    async (_, inputOf) => {
      const raw = literalBlock(onesSheet);
      expect(plain(inflateRawSync(raw))).toEqual(onesSheet);
      const bytes = buildArchive(bookEntries({ [SHEET_PATH]: { content: onesSheet, raw } }));

      expect(bufferedRows(bytes)).toHaveLength(4000);
      expect(await streamedRows(inputOf(bytes))).toHaveLength(4000);
    }
  );

  it('never reads wrong values from shared strings cut at any byte', async () => {
    const whole = deflateRawSync(SHARED_STRINGS);
    const cutBetweenBlocks = deflateRawSync(FIRST_STRING, { finishFlush: constants.Z_SYNC_FLUSH });
    const cuts = Array.from({ length: whole.length - 1 }, (_, cut) => whole.subarray(0, cut + 1));

    for (const raw of [cutBetweenBlocks, ...cuts]) {
      const bytes = buildArchive(bookEntries({ [STRINGS_PATH]: { content: SHARED_STRINGS, raw } }));
      expect(failureOf(() => parseExcel(bytes)).code).toBe('INVALID_FILE');
      for (const [, inputOf] of STREAM_INPUTS) {
        const outcome = await streamedRows(inputOf(bytes)).catch(
          (error: ExcelBridgeError) => error.code
        );
        expect(['INVALID_FILE', EXPECTED_ROWS]).toContainEqual(outcome);
      }
    }
  });

  it('accepts an empty part without a DEFLATE stream and bytes after the last block', async () => {
    const raw = plain(Buffer.concat([deflateRawSync(TEXT_SHEET), Buffer.from('trailing')]));
    const bytes = buildArchive([
      ...bookEntries({ [SHEET_PATH]: { raw } }),
      { name: 'xl/empty.xml', content: new Uint8Array(0), raw: new Uint8Array(0) },
    ]);

    expect(bufferedRows(bytes)).toEqual(EXPECTED_ROWS);
    expect(bufferedRows(patchWorkbook(bytes, [{ sheet: 'S', cell: 'A2', value: 8 }]))[1]).toEqual([
      8,
    ]);
    for (const [, inputOf] of STREAM_INPUTS) {
      expect(await streamedRows(inputOf(bytes))).toEqual(EXPECTED_ROWS);
    }
  });

  it('reads a part that is shorter than its declared size', () => {
    const declaredSize = TEXT_SHEET.length + 50;
    const bytes = buildArchive(bookEntries({ [SHEET_PATH]: { declaredSize } }));

    expect(bufferedRows(bytes)).toEqual(EXPECTED_ROWS);
  });

  it('keeps the error codes for a method it does not know', async () => {
    const used = buildArchive(bookEntries({ [SHEET_PATH]: { method: 12 } }));
    const unused = buildArchive([...bookEntries(), { name: 'x.bin', content: PNG, method: 12 }]);

    expect(failureOf(() => parseExcel(used)).code).toBe('INVALID_FILE');
    await expect(streamedRows(used)).rejects.toMatchObject({ code: 'UNSUPPORTED' });
    expect(bufferedRows(unused)).toEqual(EXPECTED_ROWS);
    expect(await streamedRows(unused)).toEqual(EXPECTED_ROWS);
  });
});

describe('size limits', () => {
  const large = sheetXml(numberRows(20_000));
  const lying = buildArchive(
    bookEntries({ [SHEET_PATH]: { content: large, method: STORED, declaredSize: 0 } })
  );

  it.each(['maxPartBytes', 'maxTotalBytes'] as const)(
    'ExcelReader applies %s to a stored part that declares 0 bytes',
    limit => {
      const reader = new ExcelReader({ [limit]: 50_000 });
      expect(failureOf(() => reader.parseFromBuffer(lying))).toMatchObject({
        code: 'LIMIT_EXCEEDED',
        limit,
      });
    }
  );

  it.each(['maxPartBytes', 'maxTotalBytes'] as const)(
    'fillTemplate applies %s to a stored part that declares 0 bytes',
    limit => {
      expect(failureOf(() => fillTemplate(lying, {}, { [limit]: 50_000 }))).toMatchObject({
        code: 'LIMIT_EXCEEDED',
        limit,
      });
    }
  );

  it.each(STREAM_INPUTS)('stops inflating %s soon after maxPartBytes', async (_, inputOf) => {
    const zeros = new Uint8Array(50_000_000);
    const bytes = buildArchive(bookEntries({ 'xl/workbook.xml': { content: zeros } }));
    const failure = await streamedRows(inputOf(bytes), { maxPartBytes: 1000 }).catch(
      (error: ExcelBridgeError) => error
    );

    expect(failure).toMatchObject({ code: 'LIMIT_EXCEEDED', limit: 'maxPartBytes' });
    const inflated = Number(/at least (\d+) bytes/.exec((failure as Error).message)?.[1]);
    expect(inflated).toBeLessThan(200_000);
  });
});

describe('hostile archives', () => {
  const SLOWEST_READ_MS = 1000;
  const EMPTY_FIXED_BLOCK_BITS = 10;

  const emptyFixedBlocks = (count: number): Uint8Array => {
    const bytes = new Uint8Array((count * EMPTY_FIXED_BLOCK_BITS) / 8);
    for (let block = 0; block < count; block++) {
      const typeBit = block * EMPTY_FIXED_BLOCK_BITS + 1;
      bytes[typeBit >> 3] |= 1 << (typeBit & 7);
    }
    return bytes;
  };

  it('reads a sheet behind 800,000 empty blocks without rebuilding their tables', async () => {
    const raw = plain(Buffer.concat([emptyFixedBlocks(800_000), deflateRawSync(TEXT_SHEET)]));
    expect(plain(inflateRawSync(raw))).toEqual(TEXT_SHEET);
    const bytes = buildArchive(bookEntries({ [SHEET_PATH]: { raw } }));

    const started = performance.now();
    expect(bufferedRows(bytes)).toEqual(EXPECTED_ROWS);
    expect(performance.now() - started).toBeLessThan(SLOWEST_READ_MS);

    const streamStarted = performance.now();
    expect(await streamedRows(bytes)).toEqual(EXPECTED_ROWS);
    expect(performance.now() - streamStarted).toBeLessThan(SLOWEST_READ_MS);
  });

  it('reads a sheet that was flushed after every row', async () => {
    const flushed = { strategy: constants.Z_FIXED, finishFlush: constants.Z_SYNC_FLUSH };
    const [open, close] = Buffer.from(sheetXml('|')).toString().split('|');
    const rows = Array.from({ length: 2000 }, (_, row) => `<row><c><v>${row}</v></c></row>`);
    const raw = plain(
      Buffer.concat([
        ...[open, ...rows].map(text => deflateRawSync(text, flushed)),
        deflateRawSync(close),
      ])
    );
    const content = sheetXml(rows.join(''));
    const bytes = buildArchive(bookEntries({ [SHEET_PATH]: { content, raw } }));
    const expected = rows.map((_, row) => [row]);

    expect(bufferedRows(bytes)).toEqual(expected);
    for (const [, inputOf] of STREAM_INPUTS) {
      expect(await streamedRows(inputOf(bytes))).toEqual(expected);
    }
  });

  it('never drops a sheet when a length in the directory is damaged', () => {
    const names = ['First', 'Second', 'Third'];
    const intact = new ExcelWriter().createWorkbookBuffer(
      names.map(name => ({ data: [[name]], options: { name } }))
    );
    const view = Buffer.from(intact);
    const starts: number[] = [];
    const signature = Buffer.from(u32(DIRECTORY_ENTRY));
    for (let at = view.indexOf(signature); at >= 0; at = view.indexOf(signature, at + 1)) {
      starts.push(at);
    }
    const sheetsOf = (bytes: Uint8Array): string[] =>
      parseExcel(bytes).sheets.map(sheet => String(sheet.data[0][0].value));
    expect(starts.length).toBeGreaterThan(names.length);

    let rejected = 0;
    for (const [index, start] of starts.entries()) {
      const nextRecordBytes = (starts[index + 2] ?? intact.length) - (starts[index + 1] ?? start);
      for (const field of [28, 30, 32]) {
        for (const growth of [1, 46, nextRecordBytes, 0xffff]) {
          const damaged = Buffer.from(intact);
          damaged.writeUInt16LE(
            Math.min(0xffff, damaged.readUInt16LE(start + field) + growth),
            start + field
          );
          for (const read of [
            () => sheetsOf(plain(damaged)),
            () =>
              sheetsOf(patchWorkbook(plain(damaged), [{ sheet: 'First', cell: 'B1', value: 1 }])),
          ]) {
            let outcome: unknown;
            try {
              outcome = read();
            } catch (error) {
              outcome = (error as ExcelBridgeError).code;
              rejected++;
            }
            expect(['INVALID_FILE', names]).toContainEqual(outcome);
          }
        }
      }
    }
    expect(rejected).toBeGreaterThan(starts.length);
  });
});

describe('Buffer input', () => {
  it('returns stored images as plain bytes of their own', () => {
    const written = new ExcelWriter().createWorkbookBuffer([imageSheet()]);
    const pooled = Buffer.alloc(written.length + 1000);
    pooled.set(written, 500);
    const input = pooled.subarray(500, 500 + written.length);
    const [parsed] = new ExcelReader({ images: readImages() }).parseFromBuffer(input).sheets[0]
      .images ?? [undefined];

    expect(parsed?.data.constructor).toBe(Uint8Array);
    expect(parsed?.data.buffer.byteLength).toBe(PNG.length);
    pooled.fill(0);
    expect(parsed?.data).toEqual(PNG);
  });

  it('detects the format of a workbook in the middle of a larger buffer', () => {
    const written = createXlsbBuffer([{ data: [['a']] }]);
    const pooled = Buffer.concat([Buffer.alloc(7), written, Buffer.alloc(9)]);

    expect(detectSpreadsheetFormat(pooled.subarray(7, 7 + written.length))).toBe('xlsb');
  });
});
