import { describe, expect, it } from 'vitest';
import { ALL_PARTS } from './helpers/workbook-parts';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { XMLValidator } from 'fast-xml-parser';
import {
  ExcelWriter,
  Workbook,
  note,
  parseExcel as parseExcelWithOptions,
  readNotes,
  readThreadedComments,
  threadedComment,
} from '../src';
import type { ExcelData, SheetNote, SheetThreadedComment, ThreadedCommentOptions } from '../src';
import { buildXlsx, REL_NS } from './helpers/xlsx';

const parseExcel = (input: Uint8Array) =>
  parseExcelWithOptions(input, { notes: readNotes(), threadedComments: readThreadedComments() });

const write = (sheets: ExcelData[]) => new ExcelWriter().createWorkbookBuffer(sheets);

const files = (bytes: Uint8Array) =>
  Object.fromEntries(
    Object.entries(unzipSync(bytes)).map(([path, content]) => [path, strFromU8(content)])
  );

const monday = new Date(Date.UTC(2024, 4, 6, 9, 30, 15, 678));
const tuesday = new Date(Date.UTC(2024, 4, 7, 14, 0));

const thread: ThreadedCommentOptions = {
  author: 'Ana',
  text: 'Is this number final?',
  date: monday,
  replies: [{ author: 'Ben', text: 'Yes, signed off.', date: tuesday }],
  resolved: true,
};

const GUID = /^\{[0-9A-F]{8}-[0-9A-F]{4}-4[0-9A-F]{3}-[89AB][0-9A-F]{3}-[0-9A-F]{12}\}$/;

describe('threadedComment()', () => {
  it('normalises the cell, rounds dates to hundredths and keeps only the options given', () => {
    expect(threadedComment('$b$2', thread).threadedComment).toEqual({
      cell: 'B2',
      author: 'Ana',
      text: 'Is this number final?',
      date: new Date(Date.UTC(2024, 4, 6, 9, 30, 15, 670)),
      replies: [{ author: 'Ben', text: 'Yes, signed off.', date: tuesday }],
      resolved: true,
    });
    const plain = threadedComment('A1', { author: 'Ana', text: '', replies: [], resolved: false });
    expect(Object.keys(plain.threadedComment)).toEqual(['cell', 'author', 'text', 'date']);
    expect(
      threadedComment('A1', {
        author: 'Ana',
        text: 'x',
        date: monday,
        replies: [{ author: 'B', text: 'y' }],
      }).threadedComment.replies?.[0].date
    ).toEqual(new Date(Date.UTC(2024, 4, 6, 9, 30, 15, 670)));
  });

  it.each<[() => unknown, string]>([
    [() => threadedComment('A1:B2', thread), 'goes on one cell, not the range A1:B2'],
    [() => threadedComment('nope', thread), 'Invalid range format'],
    [() => threadedComment('A1', null as never), 'The threaded comment on A1 needs an author'],
    [() => threadedComment('A1', { ...thread, author: ' ' }), 'needs an author'],
    [() => threadedComment('A1', { ...thread, text: 5 as never }), 'needs text'],
    [() => threadedComment('A1', { ...thread, text: 'x'.repeat(32768) }), "over Excel's limit"],
    [
      () => threadedComment('A1', { ...thread, date: new Date(Number.NaN) }),
      'must be a valid Date',
    ],
    [() => threadedComment('A1', { ...thread, replies: 'x' as never }), 'must be an array'],
    [() => threadedComment('A1', { ...thread, resolved: 'yes' as never }), 'must be true or false'],
    [
      () => threadedComment('A1', { ...thread, replies: [{ author: '', text: 'x' }] }),
      'The reply on A1 needs an author',
    ],
    [
      () => threadedComment('A1', { ...thread, replies: [null as never] }),
      'The reply on A1 needs an author',
    ],
  ])('rejects bad input %#', (create, message) => {
    expect(create).toThrow(message);
  });
});

describe('writing threaded comments', () => {
  const bytes = write([
    {
      data: [['Total', 120]],
      threadedComments: [
        threadedComment('B1', thread),
        threadedComment('A1', { author: 'Ben', text: 'Check <&> "quotes"', date: tuesday }),
      ],
      notes: [note('C1', 'Classic note', { author: 'Finance' })],
    },
    { data: [] },
    {
      data: [],
      threadedComments: [
        threadedComment('D4', { author: 'Cleo', text: 'Third sheet', date: monday }),
      ],
    },
  ]);
  const parts = files(bytes);

  it('writes well-formed parts with content types and relationships', () => {
    for (const path of Object.keys(parts).filter(name => /comment|person|vml/i.test(name))) {
      expect(XMLValidator.validate(parts[path]), path).toBe(true);
    }
    const types = parts['[Content_Types].xml'];
    expect(types).toContain(
      '<Override PartName="/xl/threadedComments/threadedComment1.xml" ContentType="application/vnd.ms-excel.threadedcomments+xml"/>'
    );
    expect(types).toContain(
      '<Override PartName="/xl/threadedComments/threadedComment2.xml" ContentType="application/vnd.ms-excel.threadedcomments+xml"/>'
    );
    expect(types.match(/person\+xml/g)).toHaveLength(1);
    expect(parts['xl/_rels/workbook.xml.rels']).toContain(
      'Type="http://schemas.microsoft.com/office/2017/10/relationships/person" Target="persons/person.xml"'
    );
    expect(parts['xl/worksheets/_rels/sheet1.xml.rels']).toContain(
      'Id="rId3" Type="http://schemas.microsoft.com/office/2017/10/relationships/threadedComment" Target="../threadedComments/threadedComment1.xml"'
    );
    expect(parts['xl/worksheets/_rels/sheet3.xml.rels']).toContain(
      'Target="../threadedComments/threadedComment2.xml"'
    );
    expect(parts['xl/worksheets/sheet1.xml']).toContain('<legacyDrawing r:id="rId1"/>');
  });

  it('writes the threads with replies, dates, resolution and person ids', () => {
    const xml = parts['xl/threadedComments/threadedComment1.xml'];
    const ids = [...xml.matchAll(/ id="([^"]+)"/g)].map(match => match[1]);
    const people = Object.fromEntries(
      [...parts['xl/persons/person.xml'].matchAll(/displayName="([^"]+)" id="([^"]+)"/g)].map(
        ([, name, id]) => [name, id]
      )
    );

    expect(Object.keys(people)).toEqual(['Ben', 'Ana', 'Cleo']);
    expect(parts['xl/persons/person.xml']).toContain(
      `<person displayName="Ana" id="${people.Ana}" userId="Ana" providerId="None"/>`
    );
    expect([...ids, ...Object.values(people)].every(id => GUID.test(id))).toBe(true);
    expect(new Set(ids).size).toBe(3);
    expect(xml).toContain(
      `<threadedComment ref="A1" dT="2024-05-07T14:00:00.00" personId="${people.Ben}" id="${ids[0]}"><text>Check &lt;&amp;&gt; "quotes"</text></threadedComment>`
    );
    expect(xml).toContain(
      `<threadedComment ref="B1" dT="2024-05-06T09:30:15.67" personId="${people.Ana}" id="${ids[1]}" done="1"><text>Is this number final?</text></threadedComment><threadedComment ref="B1" dT="2024-05-07T14:00:00.00" personId="${people.Ben}" id="${ids[2]}" parentId="${ids[1]}"><text>Yes, signed off.</text></threadedComment>`
    );
  });

  it('writes the same ids for the same input', () => {
    const again = files(
      write([
        {
          data: [['Total', 120]],
          threadedComments: [
            threadedComment('B1', thread),
            threadedComment('A1', { author: 'Ben', text: 'Check <&> "quotes"', date: tuesday }),
          ],
          notes: [note('C1', 'Classic note', { author: 'Finance' })],
        },
        { data: [] },
        {
          data: [],
          threadedComments: [
            threadedComment('D4', { author: 'Cleo', text: 'Third sheet', date: monday }),
          ],
        },
      ])
    );

    expect(again['xl/threadedComments/threadedComment1.xml']).toBe(
      parts['xl/threadedComments/threadedComment1.xml']
    );
    expect(again['xl/persons/person.xml']).toBe(parts['xl/persons/person.xml']);
  });

  it('writes one comments part with the legacy text and the notes of the sheet', () => {
    const comments = parts['xl/comments1.xml'];
    const id = /<threadedComment ref="B1"[^>]* id="([^"]+)"/.exec(
      parts['xl/threadedComments/threadedComment1.xml']
    )?.[1];

    expect(comments).toContain(
      'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="xr" xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision"'
    );
    expect(comments).toContain(`<author>tc=${id}</author>`);
    expect(comments).toContain('<author>Finance</author>');
    expect(comments).toContain(`<comment ref="B1" authorId="1" shapeId="0" xr:uid="${id}">`);
    expect(comments).toContain(
      '[Threaded comment]\n\nYour version of Excel allows you to read this threaded comment; however, any edits to it will get removed if the file is opened in a newer version of Excel. Learn more: https://go.microsoft.com/fwlink/?linkid=870924\n\nComment:\n    Is this number final?\nReply:\n    Yes, signed off.</t>'
    );
    expect(comments).toMatch(/<comment ref="C1" authorId="2"><text>/);
    expect(comments.indexOf('ref="A1"')).toBeLessThan(comments.indexOf('ref="B1"'));
    expect(parts['xl/drawings/vmlDrawing1.vml'].match(/ObjectType="Note"/g)).toHaveLength(3);
    expect(Object.keys(parts).filter(path => path.startsWith('xl/comments'))).toEqual([
      'xl/comments1.xml',
      'xl/comments2.xml',
    ]);
  });

  it('rejects two comments on one cell and entries not made by the helpers', () => {
    expect(() =>
      write([
        {
          data: [],
          threadedComments: [threadedComment('A1', thread)],
          notes: [note('A1', 'Note')],
        },
      ])
    ).toThrow('Cell A1 has two comments: a cell takes one note or one threaded comment');
    expect(() =>
      write([
        {
          data: [],
          threadedComments: [threadedComment('A1', thread), threadedComment('$A$1', thread)],
        },
      ])
    ).toThrow('Cell A1 has two comments');
    expect(() =>
      write([
        {
          data: [],
          threadedComments: [threadedComment('A1', thread)],
          notes: [note('B1', 'x'), note('B1', 'y')],
        },
      ])
    ).toThrow('Two notes on cell B1');
    expect(() =>
      write([
        {
          data: [],
          threadedComments: [threadedComment('A1', thread)],
          notes: [{ note: { cell: 'B1', text: 'x' } } as unknown as SheetNote],
        },
      ])
    ).toThrow('Create each entry of notes with note()');
    expect(() =>
      write([
        {
          data: [],
          threadedComments: [
            {
              threadedComment: threadedComment('A1', thread).threadedComment,
            } as unknown as SheetThreadedComment,
          ],
        },
      ])
    ).toThrow('Create each entry of threadedComments with threadedComment()');
  });

  it('writes the current time when an entry lost its date', () => {
    const entry = threadedComment('A1', thread);
    const xml = files(
      write([
        {
          data: [],
          threadedComments: [
            { ...entry, threadedComment: { ...entry.threadedComment, date: undefined } },
          ],
        },
      ])
    )['xl/threadedComments/threadedComment1.xml'];

    expect(xml).toMatch(/dT="\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}\.\d{2}"/);
  });
});

describe('reading threaded comments', () => {
  it('reads threads, replies, dates and resolution back, and leaves the placeholders out of notes', () => {
    const sheet = parseExcel(
      write([
        {
          data: [],
          threadedComments: [
            threadedComment('B1', thread),
            threadedComment('A2', { author: 'Ben', text: 'Open', date: tuesday }),
          ],
          notes: [note('C1', 'Classic')],
        },
      ])
    ).sheets[0];

    expect(sheet.threadedComments).toEqual([
      { cell: 'B1', ...threadedComment('B1', thread).threadedComment },
      { cell: 'A2', author: 'Ben', text: 'Open', date: tuesday },
    ]);
    expect(sheet.notes).toEqual([{ cell: 'C1', text: 'Classic' }]);
    expect(
      parseExcelWithOptions(
        write([{ data: [], threadedComments: [threadedComment('A1', thread)] }])
      ).sheets[0]
    ).not.toHaveProperty('threadedComments');
  });

  const THREADED_REL = 'http://schemas.microsoft.com/office/2017/10/relationships/threadedComment';
  const foreign = (threads: string, persons?: string, workbookRels?: string) =>
    buildXlsx('<sheetData/>', {
      'xl/worksheets/_rels/sheet1.xml.rels': strToU8(
        `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${THREADED_REL}" Target="../threadedComments/threadedComment1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments1.xml"/></Relationships>`
      ),
      'xl/threadedComments/threadedComment1.xml': strToU8(threads),
      'xl/comments1.xml': strToU8(
        `<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>tc={1}</author><author>Kim</author></authors><commentList><comment ref="A1" authorId="0"><text><t>[Threaded comment]</t></text></comment><comment ref="C3" authorId="1"><text><t>Real note</t></text></comment></commentList></comments>`
      ),
      ...(persons ? { 'xl/persons/person.xml': strToU8(persons) } : {}),
      ...(workbookRels ? { 'xl/_rels/workbook.xml.rels': strToU8(workbookRels) } : {}),
    });

  it('reads threads written by Excel, with time zones, missing people and stray replies', () => {
    const sheet = parseExcel(
      foreign(
        `<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><threadedComment ref="a1" dT="2023-02-03T04:05:06.7" personId="{P1}" id="{1}" done="0"><text>Line_x000a_two</text></threadedComment><threadedComment ref="A1" dT="2023-02-03T05:00+02:00" personId="{P9}" id="{2}" parentId="{1}"><text>Reply</text></threadedComment><threadedComment ref="B2" dT="soon" id="{3}" parentId="{404}"><text>Orphan</text></threadedComment><threadedComment ref="B2" id="{4}"><text/></threadedComment><threadedComment id="{5}"><text>No cell</text></threadedComment></ThreadedComments>`,
        `<personList xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><person displayName="Kim Lee" id="{P1}"/><person id="{P2}"/><person displayName="No id"/></personList>`,
        `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId9" Type="http://schemas.microsoft.com/office/2017/10/relationships/person" Target="/xl/persons/person.xml"/></Relationships>`
      )
    ).sheets[0];

    expect(sheet.threadedComments).toEqual([
      {
        cell: 'A1',
        author: 'Kim Lee',
        text: 'Line\ntwo',
        date: new Date(Date.UTC(2023, 1, 3, 4, 5, 6, 700)),
        replies: [{ author: '', text: 'Reply', date: new Date(Date.UTC(2023, 1, 3, 3, 0)) }],
      },
      { cell: 'B2', author: '', text: '' },
    ]);
    expect(sheet.notes).toEqual([{ cell: 'C3', text: 'Real note', author: 'Kim' }]);
  });

  it('reads threads without a person part and skips a broken part', () => {
    const threads = `<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><threadedComment ref="A1" personId="{P1}" id="{1}"><text>Hi</text></threadedComment></ThreadedComments>`;

    expect(parseExcel(foreign(threads)).sheets[0].threadedComments).toEqual([
      { cell: 'A1', author: '', text: 'Hi' },
    ]);
    expect(parseExcel(foreign('<broken')).sheets[0]).not.toHaveProperty('threadedComments');
  });
});

describe('threaded comments in a Workbook', () => {
  const source = () =>
    write([
      {
        data: [['a', 'b']],
        threadedComments: [threadedComment('B1', thread)],
        notes: [note('A1', 'Classic')],
        options: { name: 'S' },
      },
    ]);

  it('keeps threaded comments and notes through a round trip', () => {
    const original = source();
    const again = Workbook.fromBuffer(original, ALL_PARTS).toBuffer();

    expect(parseExcel(again).sheets[0].threadedComments).toEqual(
      parseExcel(original).sheets[0].threadedComments
    );
    expect(parseExcel(again).sheets[0].notes).toEqual([{ cell: 'A1', text: 'Classic' }]);
    expect(files(again)['xl/threadedComments/threadedComment1.xml']).toBe(
      files(original)['xl/threadedComments/threadedComment1.xml']
    );
  });

  it('sets, lists and removes threaded comments', () => {
    const workbook = Workbook.fromBuffer(source(), ALL_PARTS);
    workbook.setThreadedComment('S', 'C1', { author: 'Dee', text: 'New', date: tuesday });
    workbook.setThreadedComment('S', 'b1', { author: 'Dee', text: 'Replaced', date: tuesday });

    expect(() => workbook.setThreadedComment('S', 'A1', thread)).toThrow(
      'Cell A1 already has a note; remove it first'
    );
    const [listed] = workbook.getThreadedComments('S');
    listed.text = 'changed';
    expect(workbook.getThreadedComments('S')).toEqual([
      { cell: 'C1', author: 'Dee', text: 'New', date: tuesday },
      { cell: 'B1', author: 'Dee', text: 'Replaced', date: tuesday },
    ]);

    workbook.removeThreadedComment('S', '$C$1');
    expect(parseExcel(workbook.toBuffer()).sheets[0].threadedComments).toEqual([
      { cell: 'B1', author: 'Dee', text: 'Replaced', date: tuesday },
    ]);
  });

  it('copies replies when listing and moves threads with inserted rows', () => {
    const workbook = Workbook.fromBuffer(source(), ALL_PARTS);
    const [listed] = workbook.getThreadedComments('S');
    listed.replies?.push({ author: 'X', text: 'y' });

    expect(workbook.getThreadedComments('S')[0].replies).toHaveLength(1);

    workbook.insertRows('S', 0, 2);
    expect(workbook.getThreadedComments('S').map(entry => entry.cell)).toEqual(['B3']);
    workbook.deleteRows('S', 2, 1);
    expect(workbook.getThreadedComments('S')).toEqual([]);
  });

  it('prefers the threaded comment when a loaded note shares its cell', () => {
    const unzipped = unzipSync(source());
    unzipped['xl/comments1.xml'] = strToU8(
      strFromU8(unzipped['xl/comments1.xml']).replace('<comment ref="A1"', '<comment ref="B1"')
    );
    const workbook = Workbook.fromBuffer(zipSync(unzipped), ALL_PARTS);

    expect(workbook.getNotes('S')).toEqual([]);
    expect(workbook.getThreadedComments('S').map(entry => entry.cell)).toEqual(['B1']);
  });
});
