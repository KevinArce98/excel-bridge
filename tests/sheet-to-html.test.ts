import { describe, expect, it } from 'vitest';
import { ExcelReader, ExcelWriter, hyperlink, sheetToHtml } from '../src';
import type { ParsedSheet } from '../src';

const roundTrip = (
  sheet: Parameters<ExcelWriter['createWorkbookBuffer']>[0][number]
): ParsedSheet =>
  new ExcelReader().parseFromBuffer(new ExcelWriter().createWorkbookBuffer([sheet])).sheets[0];

describe('sheetToHtml', () => {
  it('renders a table with escaped, formatted text', () => {
    const sheet = roundTrip({
      data: [
        ['Name', 'Price', 'When', 'Ok', 'Error'],
        ['<b>Tea & "cake"</b>', 1234.5, new Date(2024, 0, 15), true, { error: '#N/A' }],
        ["it's\nfine", 0.25, null, false, null],
      ],
      styles: {
        '1-1': { numberFormat: '#,##0.00' },
        '1-2': { numberFormat: 'yyyy-mm-dd' },
        '2-1': { numberFormat: '0%' },
      },
    });

    expect(sheetToHtml(sheet)).toBe(
      '<table>' +
        '<tr><td>Name</td><td>Price</td><td>When</td><td>Ok</td><td>Error</td></tr>' +
        '<tr><td>&lt;b&gt;Tea &amp; &quot;cake&quot;&lt;/b&gt;</td><td>1,234.50</td><td>2024-01-15</td><td>TRUE</td><td>#N/A</td></tr>' +
        '<tr><td>it&#39;s<br/>fine</td><td>25%</td><td></td><td>FALSE</td><td></td></tr>' +
        '</table>'
    );
  });

  it('turns merged ranges into rowspan and colspan', () => {
    const sheet = roundTrip({
      data: [
        ['Title', null, null],
        ['a', 'b', 'c'],
        ['d', null, 'e'],
        [null, null, 'f'],
      ],
      mergeCells: ['A1:C1', 'A3:B4'],
    });

    expect(sheetToHtml(sheet)).toBe(
      '<table>' +
        '<tr><td colspan="3">Title</td></tr>' +
        '<tr><td>a</td><td>b</td><td>c</td></tr>' +
        '<tr><td rowspan="2" colspan="2">d</td><td>e</td></tr>' +
        '<tr><td>f</td></tr>' +
        '</table>'
    );
  });

  it('extends the table to cover merged ranges past the data', () => {
    const { data } = roundTrip({ data: [['x']] });
    expect(sheetToHtml({ data, mergeCells: ['A1:B2'] })).toBe(
      '<table><tr><td rowspan="2" colspan="2">x</td></tr><tr></tr></table>'
    );
  });

  it('adds an id, editable cells, a header and a footer', () => {
    expect(
      sheetToHtml(roundTrip({ data: [['a']] }), {
        id: 'report"1',
        editable: true,
        header: '<div>',
        footer: '</div>',
      })
    ).toBe(
      '<div><table id="report&quot;1"><tr><td><span contenteditable="true">a</span></td></tr></table></div>'
    );
  });

  it('links web and mail hyperlinks and leaves other links as text', () => {
    const sheet = roundTrip({
      data: [['site', 'mail', 'inside']],
      hyperlinks: [
        hyperlink.url('A1', 'https://example.com/?a=1&b=2'),
        hyperlink.email('B1', 'team@example.com'),
        hyperlink.internal('C1', "'Sheet1'!A1"),
      ],
    });

    expect(sheetToHtml(sheet)).toBe(
      '<table><tr>' +
        '<td><a href="https://example.com/?a=1&amp;b=2">site</a></td>' +
        '<td><a href="mailto:team@example.com">mail</a></td>' +
        '<td>inside</td>' +
        '</tr></table>'
    );
  });

  it('renders holes, empty rows and a sheet without data', () => {
    const data: ParsedSheet['data'] = [];
    data[1] = [];
    expect(sheetToHtml({ data })).toBe('<table><tr></tr><tr></tr></table>');
    expect(sheetToHtml({ data: [] })).toBe('<table></table>');
  });
});
