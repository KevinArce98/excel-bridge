import { describe, expect, it } from 'vitest';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import * as XLSX from '@e965/xlsx';
import { createXlsbBuffer, isExcelBridgeError, parseXlsb } from '../src';
import { makeRng } from './helpers/random-xml';
import type { Rng } from './helpers/random-xml';
import { f64, u16, u32 } from './helpers/xls';
import {
  BRT,
  brt,
  buildXlsb,
  cell,
  numberCell,
  richString,
  rk,
  rowHeader,
  sheetBin,
  shortCell,
  sstBin,
  stringCell,
  stylesBin,
  wide,
} from './helpers/xlsb';

const SLOWEST_PARSE_MS = 1000;
const SPECIAL_WORDS = [
  0, 1, 0x7f, 0xff, 0x3fff, 0x4000, 0xfffff, 0x7fffffff, 0xfffffffe, 0xffffffff,
];

type Parts = Record<string, Uint8Array>;

const synthetic = (): Uint8Array =>
  buildXlsb({
    sheets: [{ name: 'Values' }, { name: 'Hidden', state: 1 }],
    sheetParts: [
      sheetBin([
        brt(BRT.COL_INFO, u32(0), u32(3), u32(12 * 256), u32(0), u16(0x0202)),
        rowHeader(0, { twips: 600, flags: 0x22, spans: [[0, 6]] }),
        brt(BRT.CELL_RK, cell(0, 1), rk(45351)),
        numberCell(1, 2.5, 2),
        brt(BRT.CELL_SHARED_STRING, cell(2), u32(1)),
        brt(BRT.SHORT_BOOL, shortCell(), [1]),
        brt(BRT.SHORT_ERROR, shortCell(), [0x07]),
        brt(BRT.FORMULA_STRING, cell(5), wide('f'), u16(0), u32(0), u32(0)),
        brt(BRT.CELL_RICH_STRING, cell(6), richString('rich', { runs: [[0, 0]] })),
        rowHeader(1, { flags: 0x10 }),
        stringCell(0, 'inline'),
        brt(BRT.FORMULA_NUMBER, cell(1), f64(4), u16(0), u32(0), u32(0)),
        brt(BRT.MERGE_CELL, u32(3), u32(4), u32(0), u32(2)),
        brt(BRT.PANE, f64(1), f64(1), u32(1), u32(1), u32(0), [3]),
      ]),
      sheetBin([rowHeader(0), numberCell(0, 1)]),
    ],
    styles: stylesBin([[164, 'yyyy-mm-dd']], [0, 14, 164]),
    strings: sstBin([richString('zero'), richString('one', { phonetic: true })]),
  });

const excelBridge = (): Uint8Array =>
  createXlsbBuffer([
    {
      data: [
        ['Name', 'Amount', 'When', true, { error: '#N/A' }],
        ['Ana', 12.5, new Date(2024, 0, 2), false, 2 ** 31],
      ],
      styles: { '0-0': { bold: true, border: true }, '1-1': { numberFormat: '0.00' } },
      mergeCells: ['A4:C4'],
      options: {
        columnWidths: [20],
        rowHeights: { 0: 30 },
        hiddenRows: [2],
        freezePane: { row: 1 },
      },
    },
    { data: [['h']], options: { name: 'H', state: 'hidden' } },
  ]);

const sheetjs = (): Uint8Array => {
  const book = XLSX.utils.book_new();
  const sheet = XLSX.utils.aoa_to_sheet([
    ['a', 1, true, new Date(2024, 0, 1)],
    [2.5, 'b', { t: 'e', v: 7 }],
  ]);
  sheet['!merges'] = [XLSX.utils.decode_range('A3:B3')];
  sheet['!cols'] = [{ width: 15 }];
  XLSX.utils.book_append_sheet(book, sheet, 'S');
  return XLSX.write(book, { type: 'buffer', bookType: 'xlsb', bookSST: true });
};

const stored = (parts: Parts): Uint8Array => zipSync(parts, { level: 0 });

const corruptBytes = (bytes: Uint8Array, rng: Rng): Uint8Array => {
  const copy = new Uint8Array(bytes);
  if (copy.length === 0) return copy;
  const mode = rng.int(0, 4);
  if (mode === 0) {
    for (let count = rng.int(1, 8); count > 0; count--)
      copy[rng.int(0, copy.length - 1)] = rng.int(0, 255);
  } else if (mode === 1 && copy.length >= 4) {
    copy.set(u32(rng.pick(SPECIAL_WORDS)), rng.int(0, copy.length - 4));
  } else if (mode === 2) {
    return copy.subarray(0, rng.int(0, copy.length));
  } else if (mode === 3 && copy.length >= 2) {
    copy.set(u16(rng.pick([0, 0x80, 0xff, 0x8080, 0xffff])), rng.int(0, copy.length - 2));
  } else {
    const at = rng.int(0, copy.length - 1);
    return new Uint8Array([...copy.subarray(0, at), ...copy.subarray(at + rng.int(1, 4))]);
  }
  return copy;
};

const corrupt = (parts: Parts, rng: Rng): Uint8Array => {
  const copy = { ...parts };
  const names = Object.keys(copy);
  const binaries = names.filter(name => name.endsWith('.bin'));
  const roll = rng.int(0, 9);
  if (roll < 7) {
    const name = rng.pick(binaries);
    copy[name] = corruptBytes(copy[name], rng);
  } else if (roll === 7) {
    const name = rng.pick(names.filter(path => path.endsWith('.rels')));
    const text = strFromU8(copy[name]);
    const at = rng.int(0, text.length);
    copy[name] = strToU8(
      text.slice(0, at) + rng.pick(['"', '<', '>', "'", '&#9999999;', '']) + text.slice(at + 1)
    );
  } else if (roll === 8) {
    delete copy[rng.pick(names)];
  } else {
    return corruptBytes(stored(parts), rng);
  }
  return stored(copy);
};

const parseOrExplain = (input: Uint8Array, label: string): boolean => {
  const started = performance.now();
  let parsed: boolean;
  try {
    parseXlsb(input);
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
  ['a synthetic .xlsb with every cell record', synthetic],
  ['an .xlsb from excel-bridge', excelBridge],
  ['an .xlsb from SheetJS', sheetjs],
];

describe.each(SOURCES)('corrupted copies of %s', (name, load) => {
  const parts = unzipSync(load());

  it('is read without corruption', () => {
    expect(parseOrExplain(stored(parts), name)).toBe(true);
  });

  it('throws nothing but ExcelBridgeError and never hangs', () => {
    const rng = makeRng(name.length * 7919);
    let parsed = 0;
    for (let iteration = 0; iteration < 600; iteration++) {
      if (parseOrExplain(corrupt(parts, rng), `${name}, iteration ${iteration}`)) parsed += 1;
    }
    expect(parsed).toBeGreaterThan(0);
  });
});

describe('every byte of the synthetic parts', () => {
  const parts = unzipSync(synthetic());

  it.each([0xff, 0x00, 0x80])('survives setting each byte to 0x%s', value => {
    for (const name of Object.keys(parts).filter(path => path.endsWith('.bin'))) {
      for (let offset = 0; offset < parts[name].length; offset++) {
        const copy = new Uint8Array(parts[name]);
        copy[offset] = value;
        parseOrExplain(stored({ ...parts, [name]: copy }), `${name} byte ${offset}`);
      }
    }
  });
});
