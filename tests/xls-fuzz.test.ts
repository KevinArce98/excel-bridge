import { describe, expect, it } from 'vitest';
import { isExcelBridgeError, parseXls } from '../src';
import { fixture } from './helpers/read';
import { makeRng } from './helpers/random-xml';
import type { Rng } from './helpers/random-xml';
import {
  RECORD,
  boolErrRecord,
  buildCompoundFile,
  buildWorkbookStream,
  characters,
  colInfoRecord,
  continued,
  formatRecord,
  formulaRecord,
  formulaResult,
  labelSstRecord,
  mergedCellsRecord,
  mulRkRecord,
  numberRecord,
  paneRecord,
  record,
  rkInteger,
  rowRecord,
  styleXfs,
  u16,
  u32,
  unicodeString,
  window2Record,
  xfRecord,
} from './helpers/xls';

const SLOWEST_PARSE_MS = 1000;
const SPECIAL_WORDS = [0, 1, 0x7f, 0xff, 0x1000, 0x7fffffff, 0xfffffffa, 0xfffffffe, 0xffffffff];

const syntheticStream = () =>
  buildWorkbookStream({
    globals: [
      record(RECORD.DATEMODE, u16(1)),
      formatRecord(164, 'yyyy-mm-dd'),
      ...styleXfs(),
      xfRecord(164),
      ...continued(RECORD.SST, [
        [...u32(3), ...u32(3), ...u16(6), 0x0c, ...u16(1), ...u32(3), ...characters('abc', false)],
        [1, ...characters('日本語', true), 1, 2, 3, 4, 5, 6, 7],
        [
          ...u16(2),
          0,
          ...characters('ok', false),
          ...u16(900),
          1,
          ...characters('ж'.repeat(900), true),
        ],
      ]),
    ],
    sheets: [
      {
        name: 'Values',
        records: [
          rowRecord(0, { heightTwips: 600, flags: 0x40 }),
          colInfoRecord(0, 3, 12 * 256, 0x0202),
          numberRecord(0, 0, 45351, 16),
          mulRkRecord(1, 0, [
            [15, rkInteger(1)],
            [16, rkInteger(2)],
          ]),
          labelSstRecord(2, 0, 1),
          labelSstRecord(2, 1, 2),
          boolErrRecord(3, 0, 0x07, true),
          formulaRecord(4, 0, formulaResult.string()),
          ...continued(RECORD.STRING, [
            [...u16(4), 0, ...characters('ab', false)],
            [1, ...characters('日本', true)],
          ]),
          record(RECORD.LABEL, u16(5), u16(0), u16(15), unicodeString('label')),
          mergedCellsRecord([[6, 6, 0, 2]]),
          window2Record(0x0008),
          paneRecord(1, 1),
        ],
      },
      { name: 'Hidden', visibility: 1, records: [numberRecord(0, 0, 1)] },
    ],
  });

const corrupt = (bytes: Uint8Array, rng: Rng): Uint8Array => {
  const copy = new Uint8Array(bytes);
  const mode = rng.int(0, 3);
  if (mode === 0) {
    for (let count = rng.int(1, 12); count > 0; count--)
      copy[rng.int(0, copy.length - 1)] = rng.int(0, 255);
  } else if (mode === 1) {
    const offset = rng.chance(0.5) ? rng.int(0, 127) * 4 : rng.int(0, (copy.length >> 2) - 1) * 4;
    copy.set(u32(rng.pick(SPECIAL_WORDS)), offset);
  } else if (mode === 2) {
    return copy.subarray(0, rng.int(0, copy.length));
  } else {
    const offset = rng.int(0, copy.length - 2);
    copy.set(u16(rng.pick([0, 1, 0xff, 0x2020, 0xffff])), offset);
  }
  return copy;
};

const parseOrExplain = (input: Uint8Array, label: string): boolean => {
  const started = performance.now();
  let parsed: boolean;
  try {
    parseXls(input);
    parsed = true;
  } catch (error) {
    if (!isExcelBridgeError(error)) {
      throw new Error(`${label}: ${String(error)}`, { cause: error });
    }
    parsed = false;
  }
  const elapsed = performance.now() - started;
  if (elapsed > SLOWEST_PARSE_MS) throw new Error(`${label}: took ${Math.round(elapsed)} ms`);
  return parsed;
};

const SOURCES: Array<[string, () => Uint8Array]> = [
  ['sheetjs-values.xls', () => fixture('sheetjs-values.xls')],
  ['sheetjs-1904.xls', () => fixture('sheetjs-1904.xls')],
  [
    'a synthetic version 3 file',
    () =>
      buildCompoundFile([
        { name: 'Workbook', bytes: syntheticStream() },
        { name: '\u0005SummaryInformation', bytes: new Uint8Array(200).fill(1) },
      ]).bytes,
  ],
  [
    'a synthetic version 4 file',
    () => buildCompoundFile([{ name: 'Workbook', bytes: syntheticStream() }], { version: 4 }).bytes,
  ],
];

describe.each(SOURCES)('corrupted copies of %s', (name, load) => {
  const bytes = load();

  it('is read without corruption', () => {
    expect(parseOrExplain(bytes, name)).toBe(true);
  });

  it('throws nothing but ExcelBridgeError and never hangs', () => {
    const rng = makeRng(name.length * 7919);
    let parsed = 0;
    for (let iteration = 0; iteration < 500; iteration++) {
      if (parseOrExplain(corrupt(bytes, rng), `${name}, iteration ${iteration}`)) parsed += 1;
    }
    expect(parsed).toBeGreaterThan(0);
  });
});

describe('every byte of a small file', () => {
  it.each([0xff, 0x00, 0x80])('survives setting each byte to 0x%s', value => {
    const bytes = fixture('sheetjs-1904.xls');
    for (let offset = 0; offset < bytes.length; offset++) {
      const copy = new Uint8Array(bytes);
      copy[offset] = value;
      parseOrExplain(copy, `byte ${offset}`);
    }
  });
});
