import { describe, it, expect } from 'vitest';
import {
  ExcelWriter,
  NUMBER_FORMATS,
  createExcelWorkbookStream,
  currencyFormat,
  parseExcel,
  streamToBuffer,
} from '../src';
import { part } from './helpers/read';

describe('number format presets', () => {
  it('writes and reads back each preset', () => {
    const formats = Object.values(NUMBER_FORMATS);
    const styles = Object.fromEntries(
      formats.map((numberFormat, index) => [`0-${index}`, { numberFormat }])
    );
    const bytes = new ExcelWriter().createWorkbookBuffer([
      { data: [formats.map(() => 1.5)], styles },
    ]);

    const read = parseExcel(bytes).sheets[0].styles ?? {};
    formats.forEach((numberFormat, index) => {
      if (numberFormat !== 'yyyy-mm-dd' && numberFormat !== 'yyyy-mm-dd hh:mm') {
        expect(read[`0-${index}`]?.numberFormat).toBe(numberFormat);
      }
    });
  });

  it('builds currency formats', () => {
    expect(currencyFormat('$')).toBe('"$"#,##0.00;-"$"#,##0.00');
    expect(currencyFormat('€', { symbolAfter: true, decimals: 0 })).toBe('#,##0 "€";-#,##0 "€"');
    expect(currencyFormat('£', { negativeInParentheses: true })).toBe('"£"#,##0.00;("£"#,##0.00)');
    expect(() => currencyFormat('$', { decimals: 1.5 })).toThrow(/decimals/);
  });
});

describe('autoWidth in the streaming writer', () => {
  async function* rows() {
    yield ['short', 'a much longer heading for this column'];
    for (let index = 0; index < 5; index++) yield [`row ${index}`, index];
  }

  it('sizes columns from the first rows and still writes every row', async () => {
    const bytes = await streamToBuffer(
      createExcelWorkbookStream([{ rows: rows(), autoWidth: true }])
    );
    const expected = new ExcelWriter().createWorkbookBuffer([
      {
        data: [
          ['short', 'a much longer heading for this column'],
          ...[0, 1, 2, 3, 4].map(index => [`row ${index}`, index]),
        ],
        options: { autoWidth: true },
      },
    ]);

    const cols = (bytes: Uint8Array) =>
      part(bytes, 'xl/worksheets/sheet1.xml').match(/<cols>[\s\S]*<\/cols>/)?.[0];
    expect(cols(bytes)).toBe(cols(expected));
    expect(parseExcel(bytes).sheets[0].data).toHaveLength(6);
  });

  it('samples only autoWidthRows rows', async () => {
    const bytes = await streamToBuffer(
      createExcelWorkbookStream([
        { rows: [['a'], ['a very very very long value']], autoWidth: true, autoWidthRows: 1 },
      ])
    );

    expect(part(bytes, 'xl/worksheets/sheet1.xml')).toMatch(/<col min="1" max="1" width="\d+"/);
    expect(parseExcel(bytes).sheets[0].data[1][0].value).toBe('a very very very long value');
    await expect(
      streamToBuffer(createExcelWorkbookStream([{ rows: [], autoWidth: true, autoWidthRows: 0 }]))
    ).rejects.toThrow(/autoWidthRows/);
  });
});
