import { describe, expect, it } from 'vitest';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { createOdsBuffer, isExcelBridgeError, note, parseOds, readNotes } from '../src';
import { makeRng } from './helpers/random-xml';
import type { Rng } from './helpers/random-xml';
import {
  LIBREOFFICE_TAIL,
  buildOds,
  empty,
  float,
  frozenTable,
  metaXml,
  row,
  settingsXml,
  table,
  text,
} from './helpers/ods';

const SLOWEST_PARSE_MS = 1000;

const SPECIAL_VALUES = [
  '0',
  '-1',
  '1',
  '2',
  '1.5',
  '1e9',
  '1000000000',
  '4294967296',
  '99999999999999999999',
  'NaN',
  'Infinity',
  '',
  'abc',
  '#ff0000',
  '1in',
  '-3cm',
  'PT99999999H',
  'P-1D',
  '9999-99-99',
  'value()>=0',
  '&amp;',
];

const written = () =>
  createOdsBuffer(
    [
      {
        data: [
          ['Name', 'Qty', 'Price', 'When', 'Ok', 'Total'],
          ['Apple  pie', 3, 1.5, new Date(2024, 0, 15), true, { formula: 'B2*C2', result: 4.5 }],
          [' lead', 2, 0.25, new Date(2024, 1, 29, 10, 30), false, { formula: 'SUM(B2:B3)' }],
          ['tab\there', null, null, null, null, { error: '#N/A' }],
          ['multi\nline', { formula: "Other!A1&'My Sheet'!B2", result: 'x' }],
        ],
        styles: {
          '0-0': { bold: true, background: '#FFFF00', border: true, align: 'center' },
          '1-2': {
            numberFormat: '"$"#,##0.00',
            border: { left: 'thick', diagonal: 'thin', diagonalUp: true },
          },
          '2-2': { numberFormat: '0.00%', textRotation: -45 },
          '1-3': { numberFormat: 'dd/mm/yyyy hh:mm', fontName: 'Georgia', fontSize: 12 },
          '2-3': { numberFormat: '[h]:mm:ss' },
        },
        mergeCells: ['A7:C8'],
        notes: [note('A1', 'hello', { author: 'Ann', visible: true })],
        options: {
          name: 'Data',
          columnWidths: [20, 10],
          rowHeights: { 0: 30 },
          hiddenRows: [3],
          hiddenColumns: [4],
          freezePane: { row: 1, col: 1 },
        },
      },
      { data: [[1, 2]], options: { name: 'Other', state: 'hidden' } },
      { data: [[3]], options: { name: 'My Sheet' } },
    ],
    { title: 'Fuzz', creator: 'Tests' }
  );

const libreOffice = () =>
  buildOds({
    automaticStyles:
      '<number:currency-style style:name="N4P0"><number:currency-symbol>$</number:currency-symbol><number:number number:decimal-places="2" number:min-integer-digits="1" number:grouping="true"/></number:currency-style>' +
      '<number:currency-style style:name="N4"><style:text-properties fo:color="#ff0000"/><number:text>-</number:text><number:currency-symbol>$</number:currency-symbol><number:number number:decimal-places="2" number:min-integer-digits="1" number:grouping="true"/><style:map style:condition="value()&gt;=0" style:apply-style-name="N4P0"/></number:currency-style>' +
      '<number:date-style style:name="N5"><number:month number:style="long"/><number:text>/</number:text><number:day/><number:text>/</number:text><number:year/></number:date-style>' +
      '<style:style style:name="ce1" style:family="table-cell" style:parent-style-name="Heading" style:data-style-name="N4"><style:table-cell-properties fo:border="0.74pt solid #000000" style:rotation-angle="90"/></style:style>' +
      '<style:style style:name="ce2" style:family="table-cell" style:parent-style-name="Default" style:data-style-name="N5"/>' +
      '<style:style style:name="ro2" style:family="table-row"><style:table-row-properties style:row-height="0.3in" style:use-optimal-row-height="false"/></style:style>',
    body:
      '<table:calculation-settings><table:null-date table:date-value="1904-01-01"/></table:calculation-settings>' +
      table(
        'Sheet1',
        row(
          text(
            'Head',
            'table:style-name="ce1" table:number-columns-spanned="2" table:number-rows-spanned="2"'
          ) +
            '<table:covered-table-cell/>' +
            float(3, 'table:number-columns-repeated="3"') +
            '<table:table-cell table:style-name="ce2" office:value-type="date" office:date-value="2024-01-15"/>'
        ) +
          '<table:table-row-group>' +
          row(
            '<table:covered-table-cell table:number-columns-repeated="2"/>' +
              '<table:table-cell table:formula="of:=SUM([.C1:.E1])" office:value-type="float" office:value="9"><office:annotation office:display="true"><dc:creator>Ann</dc:creator><text:p>note <text:s text:c="3"/>x</text:p></office:annotation><text:p>9</text:p></table:table-cell>' +
              '<table:table-cell office:value-type="time" office:time-value="PT10H30M"/>',
            'table:style-name="ro2" table:visibility="collapse" table:number-rows-repeated="2"'
          ) +
          '</table:table-row-group>' +
          row(empty(5) + float(45306, 'table:style-name="ce2"')) +
          LIBREOFFICE_TAIL,
        '<table:table-column table:style-name="co1" table:number-columns-repeated="3" table:default-cell-style-name="ce2"/><table:table-column table:visibility="collapse" table:number-columns-repeated="16381"/>'
      ),
    settings: settingsXml(frozenTable('Sheet1', 1, 2)),
    meta: metaXml(
      '<meta:initial-creator>Ann</meta:initial-creator><dc:title>LibreOffice-like</dc:title>'
    ),
  });

const parseOrExplain = (bytes: Uint8Array, label: string): boolean => {
  const started = performance.now();
  let parsed: boolean;
  try {
    parseOds(bytes, { notes: readNotes() });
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

const corruptText = (xml: string, rng: Rng): string => {
  const mode = rng.int(0, 5);
  const at = rng.int(0, xml.length - 1);
  if (mode === 0) {
    return xml.replace(/="[^"]*"/g, match =>
      rng.chance(0.1) ? `="${rng.pick(SPECIAL_VALUES)}"` : match
    );
  }
  if (mode === 1) return xml.slice(0, at) + xml.slice(at + rng.int(1, 40));
  if (mode === 2)
    return (
      xml.slice(0, at) +
      rng.pick(['<', '>', '"', '&', '</a>', '<x>', '/>', "'", '&#0;', ']]>']) +
      xml.slice(at)
    );
  if (mode === 3) return xml.slice(0, at);
  if (mode === 4) {
    const length = rng.int(1, 200);
    return (
      xml.slice(0, at) + xml.slice(at, at + length).repeat(rng.int(2, 5)) + xml.slice(at + length)
    );
  }
  return xml.replace(/<(table|text|style|number|office):[\w-]+/g, match =>
    rng.chance(0.05) ? match.replace(/[a-z]$/, '') : match
  );
};

const corruptPackage = (bytes: Uint8Array, rng: Rng): Uint8Array => {
  const files = unzipSync(bytes);
  if (rng.chance(0.2)) {
    const copy = new Uint8Array(bytes);
    for (let count = rng.int(1, 12); count > 0; count--)
      copy[rng.int(0, copy.length - 1)] = rng.int(0, 255);
    return rng.chance(0.3) ? copy.subarray(0, rng.int(0, copy.length)) : copy;
  }
  const paths = Object.keys(files).filter(path => path.endsWith('.xml'));
  const path = rng.chance(0.7) ? 'content.xml' : rng.pick(paths);
  files[path] = strToU8(corruptText(strFromU8(files[path]), rng));
  if (rng.chance(0.1)) delete files[rng.pick(paths)];
  return zipSync(files);
};

const SOURCES: Array<[string, () => Uint8Array]> = [
  ['a file createOdsBuffer wrote', written],
  ['a LibreOffice-like file', libreOffice],
];

describe.each(SOURCES)('corrupted copies of %s', (name, load) => {
  const bytes = load();

  it('is read without corruption', () => {
    expect(parseOrExplain(bytes, name)).toBe(true);
  });

  it('throws nothing but ExcelBridgeError and never hangs', () => {
    const rng = makeRng(name.length * 7919);
    let parsed = 0;
    for (let iteration = 0; iteration < 400; iteration++) {
      if (parseOrExplain(corruptPackage(bytes, rng), `${name}, iteration ${iteration}`))
        parsed += 1;
    }
    expect(parsed).toBeGreaterThan(0);
  });
});

describe('every numeric attribute of a LibreOffice-like file', () => {
  it.each(SPECIAL_VALUES)('survives setting each attribute to %j', value => {
    const files = unzipSync(libreOffice());
    const content = strFromU8(files['content.xml']);
    const attributes = [...content.matchAll(/="[^"]*"/g)];
    for (const [index, match] of attributes.entries()) {
      const start = match.index ?? 0;
      const changed = `${content.slice(0, start)}="${value}"${content.slice(start + match[0].length)}`;
      parseOrExplain(zipSync({ ...files, 'content.xml': strToU8(changed) }), `attribute ${index}`);
    }
  });
});
