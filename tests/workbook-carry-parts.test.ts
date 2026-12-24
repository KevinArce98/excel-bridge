import { describe, expect, it } from 'vitest';
import { ALL_PARTS, MODEL_PARTS } from './helpers/workbook-parts';
import { strToU8 } from 'fflate';
import {
  ExcelWriter,
  Workbook,
  image,
  note,
  parseExcel,
  readFormatExtensions,
  sheetView,
  table,
} from '../src';
import { isExcelBridgeError } from '../src';
import { renameSheetInFormula } from '../src/workbook/carry-edit';
import { fixture } from './helpers/read';
import { buildCompoundFile } from './helpers/xls';
import {
  MS_RELS,
  RELS,
  addDefault,
  addPart,
  addRelationship,
  editPackage,
  expectWellFormedPackage,
  openPackage,
  replaceIn,
  text,
} from './helpers/package-parts';
import type { Files } from './helpers/package-parts';

const SPREADSHEET = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
const THREADS_NS = 'http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments';
const PERSON = '{6B9A9C9D-1F1E-4C5B-9A1A-2B3C4D5E6F70}';
const MACRO_MAIN = 'application/vnd.ms-excel.sheet.macroEnabled.main+xml';
const XLSX_MAIN = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml';

const PNG = Uint8Array.from([
  0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13, 0x49, 0x48, 0x44, 0x52, 0, 0, 0, 2,
  0, 0, 0, 2, 8, 2, 0, 0, 0,
]);

const VBA_PROJECT = buildCompoundFile([
  {
    name: 'PROJECT',
    bytes: strToU8('ID="{00000000-0000-0000-0000-000000000000}"\r\nModule=Module1\r\n'),
  },
  {
    name: 'VBA',
    children: [
      { name: '_VBA_PROJECT', bytes: Uint8Array.of(0xcc, 0x61, 0xff, 0xff, 0, 0, 0) },
      { name: 'dir', bytes: Uint8Array.of(1, 2, 3, 4) },
      { name: 'Module1', bytes: strToU8('Sub Hello()\r\nEnd Sub\r\n') },
    ],
  },
]).bytes;
const SIGNATURE = Uint8Array.of(9, 8, 7, 6, 5);

const roundTrip = (bytes: Uint8Array, edit?: (workbook: Workbook) => void): Files => {
  const workbook = Workbook.fromBuffer(bytes, ALL_PARTS);
  edit?.(workbook);
  return expectWellFormedPackage(workbook.toBuffer());
};

const macroBook = (): Uint8Array =>
  editPackage(
    new ExcelWriter().createWorkbookBuffer([
      { data: [['Run']], options: { name: 'Main', view: sheetView({ tabColor: '#FF0000' }) } },
      { data: [['x']], options: { name: 'Other' } },
    ]),
    files => {
      replaceIn(files, '[Content_Types].xml', XLSX_MAIN, MACRO_MAIN);
      addDefault(files, 'bin', 'application/vnd.ms-office.vbaProject');
      addPart(files, 'xl/vbaProject.bin', VBA_PROJECT);
      addRelationship(
        files,
        'xl/workbook.xml',
        'rId90',
        `${MS_RELS}/2006/relationships/vbaProject`,
        'vbaProject.bin'
      );
      addPart(
        files,
        'xl/vbaProjectSignature.bin',
        SIGNATURE,
        'application/vnd.ms-office.vbaProjectSignature'
      );
      addRelationship(
        files,
        'xl/vbaProject.bin',
        'rId1',
        `${MS_RELS}/2006/relationships/vbaProjectSignature`,
        'vbaProjectSignature.bin'
      );
      replaceIn(files, 'xl/workbook.xml', '<workbookPr ', '<workbookPr codeName="ThisWorkbook" ');
      replaceIn(files, 'xl/worksheets/sheet1.xml', '<sheetPr>', '<sheetPr codeName="Sheet1">');
      replaceIn(
        files,
        'xl/worksheets/sheet2.xml',
        /(<worksheet[^>]*>)/,
        '$1<sheetPr codeName="Sheet2"/>'
      );
    }
  );

describe('macros', () => {
  it('keeps the VBA project, its signature and the code names, as an .xlsm package', () => {
    const workbook = Workbook.fromBuffer(macroBook(), ALL_PARTS);
    workbook.setCellValue('Main', 1, 0, 'edited');
    const files = expectWellFormedPackage(workbook.toBuffer());

    expect(workbook.hasMacros).toBe(true);
    expect(files.get('xl/vbaProject.bin')).toEqual(VBA_PROJECT);
    expect(files.get('xl/vbaProjectSignature.bin')).toEqual(SIGNATURE);
    expect(text(files, 'xl/_rels/vbaProject.bin.rels')).toContain('vbaProjectSignature.bin');
    expect(text(files, '[Content_Types].xml')).toContain(MACRO_MAIN);
    expect(text(files, '[Content_Types].xml')).toContain(
      '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>'
    );
    expect(text(files, 'xl/workbook.xml')).toContain('<workbookPr codeName="ThisWorkbook" ');
    expect(text(files, 'xl/worksheets/sheet1.xml')).toMatch(/<sheetPr codeName="Sheet1"><tabColor/);
    expect(text(files, 'xl/worksheets/sheet2.xml')).toContain('<sheetPr codeName="Sheet2"/>');
  });

  it('gives the Blob the macro-enabled type', () => {
    expect(Workbook.fromBuffer(macroBook(), ALL_PARTS).toBlob().type).toBe(
      'application/vnd.ms-excel.sheet.macroenabled.12'
    );
  });

  it('drops the macros without workbookUnknownParts(), and reports none for other workbooks', () => {
    const workbook = Workbook.fromBuffer(macroBook(), MODEL_PARTS);
    const files = expectWellFormedPackage(workbook.toBuffer());

    expect(workbook.hasMacros).toBe(false);
    expect(files.has('xl/vbaProject.bin')).toBe(false);
    expect(text(files, '[Content_Types].xml')).toContain(XLSX_MAIN);
    expect(workbook.toBlob().type).toBe(
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    );
    expect(Workbook.create(ALL_PARTS).hasMacros).toBe(false);
    expect(Workbook.fromBuffer(fixture('hucre-unmodeled.xlsx'), ALL_PARTS).hasMacros).toBe(false);
  });
});

const thread = (id: string, ref: string, body: string, parent?: string) =>
  `<threadedComment ref="${ref}" dT="2026-12-01T10:00:00.00" personId="${PERSON}" id="${id}"${parent ? ` parentId="${parent}"` : ''}><text>${body}</text></threadedComment>`;

const THREADS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<ThreadedComments xmlns="${THREADS_NS}" xmlns:x="${SPREADSHEET}">${thread('{T1}', 'A1', 'Check this')}${thread('{T2}', 'A1', 'Done', '{T1}')}${thread('{T3}', 'B2', 'Second')}</ThreadedComments>`;

const PERSONS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<personList xmlns="${THREADS_NS}" xmlns:x="${SPREADSHEET}"><person displayName="Ana" id="${PERSON}" userId="ana@example.com" providerId="None"/></personList>`;

const threadedBook = (): Uint8Array =>
  editPackage(
    new ExcelWriter().createWorkbookBuffer([
      {
        data: [
          ['a', 'b'],
          ['c', 'd'],
        ],
        notes: [
          note('A1', '[Threaded comment]\n\nComment:\n    Check this', { author: 'tc={T1}' }),
          note('B2', '[Threaded comment]\n\nComment:\n    Second', { author: 'tc={T3}' }),
        ],
        options: { name: 'Review' },
      },
    ]),
    files => {
      addPart(
        files,
        'xl/threadedComments/threadedComment1.xml',
        THREADS,
        'application/vnd.ms-excel.threadedcomments+xml'
      );
      addRelationship(
        files,
        'xl/worksheets/sheet1.xml',
        'rId90',
        `${MS_RELS}/2017/10/relationships/threadedComment`,
        '../threadedComments/threadedComment1.xml'
      );
      addPart(files, 'xl/persons/person.xml', PERSONS, 'application/vnd.ms-excel.person+xml');
      addRelationship(
        files,
        'xl/workbook.xml',
        'rId91',
        `${MS_RELS}/2017/10/relationships/person`,
        'persons/person.xml'
      );
    }
  );

const partsLike = (files: Files, pattern: RegExp): string[] =>
  [...files.keys()].filter(path => pattern.test(path));

describe('threaded comments', () => {
  it('writes the threads and the people once, from the model', () => {
    const bytes = Workbook.fromBuffer(threadedBook(), ALL_PARTS).toBuffer();
    const files = expectWellFormedPackage(bytes);

    expect(partsLike(files, /^xl\/threadedComments\//)).toEqual([
      'xl/threadedComments/threadedComment1.xml',
    ]);
    expect(partsLike(files, /^xl\/persons\//)).toEqual(['xl/persons/person.xml']);
    expect(text(files, 'xl/_rels/workbook.xml.rels').match(/\/person"/g)).toHaveLength(1);
    expect(
      text(files, 'xl/worksheets/_rels/sheet1.xml.rels').match(/\/threadedComment"/g)
    ).toHaveLength(1);
    expect(text(files, '[Content_Types].xml').match(/person\+xml/g)).toHaveLength(1);
    expect(text(files, 'xl/persons/person.xml')).toContain('displayName="Ana"');
    expect(Workbook.fromBuffer(bytes, ALL_PARTS).getThreadedComments('Review')).toEqual(
      Workbook.fromBuffer(threadedBook(), ALL_PARTS).getThreadedComments('Review')
    );
  });

  it('moves the threads with their rows and drops those whose row is deleted', () => {
    const files = roundTrip(threadedBook(), workbook => workbook.deleteRows('Review', 0));
    const threads = text(files, 'xl/threadedComments/threadedComment1.xml');

    expect(threads).not.toContain('Check this');
    expect(threads).not.toContain('Done');
    expect(threads).toContain('ref="B1"');
  });

  it('drops a removed thread, and the parts with the last one', () => {
    const one = roundTrip(threadedBook(), workbook =>
      workbook.removeThreadedComment('Review', 'B2')
    );
    expect(text(one, 'xl/threadedComments/threadedComment1.xml')).not.toContain('Second');

    const none = roundTrip(threadedBook(), workbook => {
      workbook.removeThreadedComment('Review', 'A1');
      workbook.removeThreadedComment('Review', 'B2');
    });
    expect(partsLike(none, /^xl\/(?:threadedComments|persons)\//)).toEqual([]);
    expect(text(none, 'xl/_rels/workbook.xml.rels')).not.toContain('/person"');
  });

  it('moves a reply that carries its own reference', () => {
    const files = roundTrip(threadedBook(), workbook => workbook.insertColumns('Review', 0));
    const threads = text(files, 'xl/threadedComments/threadedComment1.xml');
    expect(threads.match(/ref="B1"/g)).toHaveLength(2);
    expect(threads).toContain('ref="C2"');
  });
});

const CONNECTIONS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<connections xmlns="${SPREADSHEET}"><connection id="1" name="Rates" type="4" refreshedVersion="8"><webPr url="https://example.com/rates"/></connection></connections>`;
const QUERY = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<queryTable xmlns="${SPREADSHEET}" name="Rates" connectionId="1" autoFormatId="16" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="1" applyPatternFormats="1" applyAlignmentFormats="0" applyWidthHeightFormats="0"/>`;
const EXTERNAL = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<externalLink xmlns="${SPREADSHEET}" xmlns:r="${RELS}"><externalBook r:id="rId1"><sheetNames><sheetName val="Rates"/></sheetNames><sheetDataSet><sheetData sheetId="0"><row r="2"><cell r="B2"><v>2</v></cell></row></sheetData></sheetDataSet></externalBook></externalLink>`;
const ITEM =
  '<?xml version="1.0"?><b:Sources xmlns:b="http://schemas.openxmlformats.org/officeDocument/2006/bibliography" SelectedStyle=""/>';
const ITEM_PROPS = `<?xml version="1.0" encoding="UTF-8" standalone="no"?>
<ds:datastoreItem ds:itemID="{11111111-2222-3333-4444-555555555555}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs/></ds:datastoreItem>`;
const CUSTOM = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="Client"><vt:lpwstr>Acme</vt:lpwstr></property></Properties>`;

const linkedBook = (): Uint8Array =>
  editPackage(
    new ExcelWriter().createWorkbookBuffer([
      { data: [[{ formula: '[1]Rates!B2*2', result: 4 }]], options: { name: 'Calc' } },
    ]),
    files => {
      addPart(
        files,
        'xl/externalLinks/externalLink1.xml',
        EXTERNAL,
        'application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml'
      );
      addRelationship(
        files,
        'xl/externalLinks/externalLink1.xml',
        'rId1',
        `${RELS}/externalLinkPath`,
        'rates.xlsx',
        true
      );
      addRelationship(
        files,
        'xl/workbook.xml',
        'rId90',
        `${RELS}/externalLink`,
        'externalLinks/externalLink1.xml'
      );
      replaceIn(
        files,
        'xl/workbook.xml',
        '</sheets>',
        '</sheets><externalReferences><externalReference r:id="rId90"/></externalReferences><definedNames><definedName name="Rate">[1]Rates!$B$2</definedName></definedNames>'
      );
      addPart(files, 'customXml/item1.xml', ITEM);
      addPart(
        files,
        'customXml/itemProps1.xml',
        ITEM_PROPS,
        'application/vnd.openxmlformats-officedocument.customXmlProperties+xml'
      );
      addRelationship(
        files,
        'customXml/item1.xml',
        'rId1',
        `${RELS}/customXmlProps`,
        'itemProps1.xml'
      );
      addRelationship(
        files,
        'xl/workbook.xml',
        'rId91',
        `${RELS}/customXml`,
        '../customXml/item1.xml'
      );
      addPart(
        files,
        'docProps/custom.xml',
        CUSTOM,
        'application/vnd.openxmlformats-officedocument.custom-properties+xml'
      );
      addRelationship(files, '', 'rId9', `${RELS}/custom-properties`, 'docProps/custom.xml');
      addPart(
        files,
        'xl/connections.xml',
        CONNECTIONS,
        'application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml'
      );
      addRelationship(files, 'xl/workbook.xml', 'rId92', `${RELS}/connections`, 'connections.xml');
      addPart(
        files,
        'xl/queryTables/queryTable1.xml',
        QUERY,
        'application/vnd.openxmlformats-officedocument.spreadsheetml.queryTable+xml'
      );
      addRelationship(
        files,
        'xl/worksheets/sheet1.xml',
        'rId1',
        `${RELS}/queryTable`,
        '../queryTables/queryTable1.xml'
      );
      addPart(
        files,
        'xl/calcChain.xml',
        `<calcChain xmlns="${SPREADSHEET}"><c r="A1" i="1"/></calcChain>`,
        'application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml'
      );
      addRelationship(files, 'xl/workbook.xml', 'rId93', `${RELS}/calcChain`, 'calcChain.xml');
      addPart(
        files,
        'xl/metadata.xml',
        `<metadata xmlns="${SPREADSHEET}"/>`,
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml'
      );
      addRelationship(files, 'xl/workbook.xml', 'rId94', `${RELS}/sheetMetadata`, 'metadata.xml');
    }
  );

describe('links, connections and custom parts', () => {
  it('keeps external links, custom XML, custom properties, connections and query tables', () => {
    const files = roundTrip(linkedBook());

    expect(text(files, 'xl/externalLinks/externalLink1.xml')).toBe(EXTERNAL);
    expect(text(files, 'xl/externalLinks/_rels/externalLink1.xml.rels')).toContain(
      'TargetMode="External"'
    );
    expect(text(files, 'customXml/item1.xml')).toBe(ITEM);
    expect(text(files, 'customXml/itemProps1.xml')).toBe(ITEM_PROPS);
    expect(text(files, 'docProps/custom.xml')).toBe(CUSTOM);
    expect(text(files, '_rels/.rels')).toContain('Target="docProps/custom.xml"');
    expect(text(files, 'xl/_rels/workbook.xml.rels')).toContain('Target="../customXml/item1.xml"');
    expect(text(files, 'xl/connections.xml')).toBe(CONNECTIONS);
    expect(text(files, 'xl/queryTables/queryTable1.xml')).toBe(QUERY);
    expect(text(files, 'xl/workbook.xml')).toMatch(
      /<\/sheets>\s*<externalReferences><externalReference r:id="rId\d+"\/><\/externalReferences>\s*<definedNames>/
    );
    expect(text(files, 'xl/worksheets/sheet1.xml')).toContain('<f>[1]Rates!B2*2</f>');
  });

  it('drops the calculation chain and cell metadata', () => {
    const files = roundTrip(linkedBook());
    expect(files.has('xl/calcChain.xml')).toBe(false);
    expect(files.has('xl/metadata.xml')).toBe(false);
    expect(text(files, '[Content_Types].xml')).not.toMatch(/calcChain|sheetMetadata/);
  });
});

const SLICER_CACHE = (
  pivotSheet: string
) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<slicerCacheDefinition xmlns="${X14}" name="Slicer_Region" sourceName="Region"><pivotTables><pivotTable tabId="${pivotSheet}" name="SalesPivot"/></pivotTables><data><tabular pivotCacheId="1"><items count="3"><i x="0" s="1"/><i x="1" s="1"/><i x="2" s="1"/></items></tabular></data></slicerCacheDefinition>`;
const SLICERS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<slicers xmlns="${X14}"><slicer name="Region" cache="Slicer_Region" caption="Region" rowHeight="241300"/></slicers>`;
const marker = (tag: string, col: number, row: number) =>
  `<xdr:${tag}><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
const SLICER_DRAWING = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:sle15="http://schemas.microsoft.com/office/drawing/2012/slicer" Requires="sle15"><xdr:twoCellAnchor editAs="oneCell">${marker('from', 4, 2)}${marker('to', 7, 12)}<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Region"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/drawing/2010/slicer"><sle:slicer xmlns:sle="http://schemas.microsoft.com/office/drawing/2010/slicer" name="Region"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></mc:Choice><mc:Fallback><xdr:twoCellAnchor editAs="oneCell">${marker('from', 4, 2)}${marker('to', 7, 12)}<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="0" name=""/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp><xdr:clientData/></xdr:twoCellAnchor></mc:Fallback></mc:AlternateContent></xdr:wsDr>`;

const slicerBook = (rebuilt = false): Uint8Array =>
  editPackage(fixture('hucre-unmodeled.xlsx'), files => {
    if (!rebuilt) {
      replaceIn(files, 'xl/pivotTables/pivotTable1.xml', 'axis="axisRow"', 'axis="axisCol"');
      replaceIn(
        files,
        'xl/pivotTables/pivotTable1.xml',
        '<rowFields count="1"><field x="0"/></rowFields><rowItems count="1"><i><x/></i></rowItems>',
        '<rowItems count="1"><i/></rowItems><colFields count="1"><field x="0"/></colFields><colItems count="1"><i><x/></i></colItems>'
      );
    }
    replaceIn(files, 'xl/workbook.xml', 'name="Pivot" sheetId="2"', 'name="Pivot" sheetId="7"');
    addPart(
      files,
      'xl/slicerCaches/slicerCache1.xml',
      SLICER_CACHE('7'),
      'application/vnd.ms-excel.slicerCache+xml'
    );
    addRelationship(
      files,
      'xl/workbook.xml',
      'rId90',
      `${MS_RELS}/2007/relationships/slicerCache`,
      'slicerCaches/slicerCache1.xml'
    );
    replaceIn(
      files,
      'xl/workbook.xml',
      '</workbook>',
      `<extLst><ext uri="{BBE1A952-AA13-448e-AADC-164F8A28A991}" xmlns:x14="${X14}"><x14:slicerCaches><x14:slicerCache r:id="rId90"/></x14:slicerCaches></ext></extLst></workbook>`
    );
    replaceIn(
      files,
      'xl/workbook.xml',
      '</sheets>',
      '</sheets><definedNames><definedName name="Slicer_Region">#N/A</definedName></definedNames>'
    );
    addPart(files, 'xl/slicers/slicer1.xml', SLICERS, 'application/vnd.ms-excel.slicer+xml');
    addRelationship(
      files,
      'xl/worksheets/sheet2.xml',
      'rId2',
      `${MS_RELS}/2007/relationships/slicer`,
      '../slicers/slicer1.xml'
    );
    addPart(
      files,
      'xl/drawings/drawing2.xml',
      SLICER_DRAWING,
      'application/vnd.openxmlformats-officedocument.drawing+xml'
    );
    addRelationship(
      files,
      'xl/worksheets/sheet2.xml',
      'rId3',
      `${RELS}/drawing`,
      '../drawings/drawing2.xml'
    );
    replaceIn(
      files,
      'xl/worksheets/sheet2.xml',
      '</worksheet>',
      `<drawing r:id="rId3"/><extLst><ext uri="{A8765BA9-456A-4dab-B4F3-ACF838C121DE}" xmlns:x14="${X14}"><x14:slicerList><x14:slicer r:id="rId2"/></x14:slicerList></ext></extLst></worksheet>`
    );
  });

describe('slicers', () => {
  it('keeps the slicer, its cache and its frame, and renumbers the sheet it filters', () => {
    const files = roundTrip(slicerBook());
    const sheet = text(files, 'xl/worksheets/sheet2.xml');
    const sheetRels = text(files, 'xl/worksheets/_rels/sheet2.xml.rels');
    const slicerId = /<x14:slicer r:id="(rId\d+)"\/>/.exec(sheet)?.[1];

    expect(text(files, 'xl/slicerCaches/slicerCache1.xml')).toContain('tabId="2"');
    expect(text(files, 'xl/workbook.xml')).toMatch(
      /<\/pivotCaches>\s*<extLst><ext uri="\{BBE1A952[^>]*><x14:slicerCaches><x14:slicerCache r:id="rId\d+"\/>/
    );
    expect(sheetRels).toContain(`Id="${slicerId}" Type="${MS_RELS}/2007/relationships/slicer"`);
    expect(text(files, 'xl/slicers/slicer1.xml')).toBe(SLICERS);
    expect(text(files, 'xl/drawings/drawing2.xml')).toBe(SLICER_DRAWING);
  });

  it('drops the slicers of a pivot table the model rebuilds, and writes that pivot table once', () => {
    const workbook = Workbook.fromBuffer(slicerBook(true), ALL_PARTS);
    const files = expectWellFormedPackage(workbook.toBuffer());

    expect(workbook.getPivotTables('Pivot').map(entry => entry.name)).toEqual(['SalesPivot']);
    expect(partsLike(files, /slicer/i)).toEqual([]);
    expect(partsLike(files, /^xl\/pivotTables\/[^/]+\.xml$/)).toEqual([
      'xl/pivotTables/pivotTable1.xml',
    ]);
    expect(text(files, 'xl/workbook.xml')).not.toContain('extLst');
    expect(text(files, 'xl/worksheets/sheet2.xml')).not.toContain('extLst');
  });

  it('drops every slicer when a pivot table it filters is dropped', () => {
    const files = roundTrip(slicerBook(), workbook => workbook.insertRows('Pivot', 3));

    expect([...files.keys()].some(path => /slicer/i.test(path))).toBe(false);
    expect(text(files, 'xl/workbook.xml')).not.toContain('extLst');
    expect(text(files, 'xl/worksheets/sheet2.xml')).not.toContain('extLst');
    expect(text(files, 'xl/drawings/drawing2.xml')).not.toContain('slicer');
  });

  const tableSlicerBook = (): Uint8Array =>
    editPackage(
      new ExcelWriter().createWorkbookBuffer([
        {
          data: [
            ['Region', 'Sales'],
            ['North', 1],
            ['South', 2],
          ],
          tables: [table('A1:B3', { name: 'Sales' })],
          options: { name: 'Data' },
        },
      ]),
      files => {
        replaceIn(files, 'xl/tables/table1.xml', ' id="1"', ' id="5"');
        addPart(
          files,
          'xl/slicerCaches/slicerCache1.xml',
          `<slicerCacheDefinition xmlns="${X14}" xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main" name="Slicer_Region" sourceName="Region"><extLst><x:ext xmlns:x="${SPREADSHEET}" uri="{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}"><x15:tableSlicerCache tableId="5" column="1"/></x:ext></extLst></slicerCacheDefinition>`,
          'application/vnd.ms-excel.slicerCache+xml'
        );
        addRelationship(
          files,
          'xl/workbook.xml',
          'rId90',
          `${MS_RELS}/2007/relationships/slicerCache`,
          'slicerCaches/slicerCache1.xml'
        );
        replaceIn(
          files,
          'xl/workbook.xml',
          '</workbook>',
          `<extLst><ext uri="{46BE6895-7355-4a93-B00E-2C351335B9C9}" xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"><x15:slicerCaches xmlns:x14="${X14}"><x14:slicerCache r:id="rId90"/></x15:slicerCaches></ext></extLst></workbook>`
        );
      }
    );

  it('points a table slicer at the table the writer renumbers', () => {
    const files = roundTrip(tableSlicerBook());
    expect(text(files, 'xl/slicerCaches/slicerCache1.xml')).toContain('tableId="1"');
  });

  it('drops a table slicer whose table is removed', () => {
    const files = roundTrip(tableSlicerBook(), workbook => workbook.removeTable('Data', 'Sales'));
    expect(files.has('xl/slicerCaches/slicerCache1.xml')).toBe(false);
  });
});

const X14_BODIES: Record<string, string> = {
  dataBar:
    '<x14:dataBar minLength="0" maxLength="100"><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/></x14:dataBar>',
  iconSet:
    '<x14:iconSet iconSet="3Stars"><x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo><x14:cfvo type="percent"><xm:f>33</xm:f></x14:cfvo><x14:cfvo type="percent"><xm:f>67</xm:f></x14:cfvo></x14:iconSet>',
  expression: '<xm:f>B1&gt;4</xm:f><x14:dxf><font><b/></font></x14:dxf>',
};

const x14Rules = (id: string, sqref: string, rule: string) =>
  `<x14:conditionalFormatting xmlns:xm="${XM}"><x14:cfRule type="${rule}" priority="2" id="${id}">${X14_BODIES[rule]}</x14:cfRule><xm:sqref>${sqref}</xm:sqref></x14:conditionalFormatting>`;

const rulesBook = (): Uint8Array =>
  editPackage(
    new ExcelWriter().createWorkbookBuffer([
      {
        data: [
          [1, 4],
          [2, 5],
          [3, 6],
        ],
        conditionalFormats: [{ type: 'dataBar', range: 'A1:A3' }],
        options: { name: 'Data' },
      },
      { data: [['x'], ['y'], ['z']], options: { name: 'Lists' } },
    ]),
    files => {
      replaceIn(
        files,
        'xl/worksheets/sheet1.xml',
        '</dataBar>',
        `</dataBar><extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="${X14}"><x14:id>{0000000A}</x14:id></ext></extLst>`
      );
      replaceIn(
        files,
        'xl/worksheets/sheet1.xml',
        '</worksheet>',
        `<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="${X14}"><x14:conditionalFormattings>${x14Rules('{0000000A}', 'A1:A3', 'dataBar')}${x14Rules('{0000000B}', 'B1:B3', 'expression')}${x14Rules('{0000000C}', 'D1:D3', 'iconSet')}</x14:conditionalFormattings></ext><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="${X14}"><x14:dataValidations count="2" xmlns:xm="${XM}"><x14:dataValidation type="list" allowBlank="1"><x14:formula1><xm:f>Lists!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>C1:C3</xm:sqref></x14:dataValidation><x14:dataValidation type="list" allowBlank="1"><x14:formula1><xm:f>Lists!$A$1:$A$2</xm:f></x14:formula1><xm:sqref>D1</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst></worksheet>`
      );
    }
  );

describe('Excel 2010 rules in the sheet extension list', () => {
  const extOf = (files: Files) => {
    const sheet = text(files, 'xl/worksheets/sheet1.xml');
    return sheet.slice(sheet.indexOf('<extLst><ext uri="{78C0'));
  };

  it('keeps the rules the model does not hold and drops the extension of a rule it rewrites', () => {
    const bytes = Workbook.fromBuffer(rulesBook(), ALL_PARTS).toBuffer();
    const ext = extOf(expectWellFormedPackage(bytes));

    expect(ext).not.toContain('{0000000A}');
    expect(ext).not.toContain('{0000000C}');
    expect(ext).toContain('{0000000B}');
    expect(ext).toContain('<xm:f>Lists!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>C1:C3</xm:sqref>');
    expect(
      parseExcel(bytes, {
        formatExtensions: readFormatExtensions(),
      }).sheets[0].conditionalFormats?.map(format => [format.type, format.range])
    ).toEqual([
      ['dataBar', 'A1:A3'],
      ['iconSet', 'D1:D3'],
    ]);
  });

  it('merges the rules it keeps into the extension the writer makes, once per uri', () => {
    const sheet = text(roundTrip(rulesBook()), 'xl/worksheets/sheet1.xml');
    const ext = extOf(roundTrip(rulesBook()));

    expect(sheet.match(/<extLst><ext uri="\{78C0D931/g)).toHaveLength(1);
    expect(ext.match(/\{78C0D931-6437-407d-A8EE-F0AAD7539E65\}/g)).toHaveLength(1);
    expect(ext).toMatch(
      /<x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="[^"]+"><x14:cfRule type="dataBar" id="\{9A5D7E00-[^"]+"/
    );
    expect(ext.match(/<x14:cfRule /g)).toHaveLength(3);
    expect(ext).toMatch(/<\/ext><ext uri="\{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF\}"/);
  });

  it('moves the ranges of its sheet and the formulas that point at the edited sheet', () => {
    const own = extOf(roundTrip(rulesBook(), workbook => workbook.insertRows('Data', 0)));
    expect(own).toContain('<xm:sqref>B2:B4</xm:sqref>');
    expect(own).toContain('<xm:f>Lists!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>C2:C4</xm:sqref>');

    const other = extOf(roundTrip(rulesBook(), workbook => workbook.insertRows('Lists', 0)));
    expect(other).toContain(
      '<xm:f>Lists!$A$2:$A$4</xm:f></x14:formula1><xm:sqref>C1:C3</xm:sqref>'
    );
  });

  it('renames the sheet its formulas point at', () => {
    const ext = extOf(roundTrip(rulesBook(), workbook => workbook.renameSheet('Lists', 'Choices')));
    expect(ext).toContain("<xm:f>'Choices'!$A$1:$A$3</xm:f>");
  });

  it('drops a validation whose list sheet is removed, and one whose cells are deleted', () => {
    const removed = extOf(roundTrip(rulesBook(), workbook => workbook.removeSheet('Lists')));
    expect(removed).not.toContain('dataValidations');
    expect(removed).toContain('{0000000B}');

    const deleted = extOf(roundTrip(rulesBook(), workbook => workbook.deleteRows('Data', 0)));
    expect(deleted).toContain('<x14:dataValidations count="1"');
    expect(deleted).toContain('<xm:sqref>C1:C2</xm:sqref>');
  });

  it('drops what it kept when every rule in it goes, and keeps the extension of the writer', () => {
    const files = roundTrip(rulesBook(), workbook => workbook.deleteColumns('Data', 1, 3));
    const ext = extOf(files);
    expect(ext).not.toContain('{0000000B}');
    expect(ext).not.toContain('dataValidations');
    expect(ext.match(/<x14:cfRule /g)).toHaveLength(1);

    const plain = roundTrip(rulesBook(), workbook => {
      workbook.deleteColumns('Data', 1, 3);
      workbook.deleteColumns('Data', 0);
    });
    expect(text(plain, 'xl/worksheets/sheet1.xml')).not.toContain('<extLst><ext uri');
  });
});

describe('part names and package limits', () => {
  it('renames a kept drawing that would collide with one the writer makes', () => {
    const bytes = editPackage(
      new ExcelWriter().createWorkbookBuffer([
        { data: [['chart']], images: [image(PNG, 'B2')], options: { name: 'Data' } },
        { data: [['pics']], images: [image(PNG, 'C3')], options: { name: 'Pics' } },
      ]),
      files =>
        replaceIn(
          files,
          'xl/drawings/drawing1.xml',
          '</xdr:wsDr>',
          `<xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="9525" cy="9525"/><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="9" name="Box"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp><xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>`
        )
    );
    const files = roundTrip(bytes);
    const kept = /Target="\.\.\/drawings\/(drawing\d+\.xml)"/.exec(
      text(files, 'xl/worksheets/_rels/sheet1.xml.rels')
    )?.[1];

    expect(kept).toBe('drawing2.xml');
    expect(text(files, `xl/drawings/${kept}`)).toContain('name="Box"');
    expect(text(files, 'xl/drawings/_rels/drawing2.xml.rels')).toContain('../media/image2.png');
    expect(text(files, 'xl/drawings/drawing1.xml')).not.toContain('Box');
    expect(files.get('xl/media/image2.png')).toEqual(PNG);
  });

  it('falls back to dropping the unknown parts when one cannot be read', () => {
    const bytes = editPackage(fixture('hucre-unmodeled.xlsx'), files =>
      replaceIn(files, 'xl/drawings/drawing1.xml', '</xdr:wsDr>', '<xdr:sp')
    );
    const files = roundTrip(bytes);
    expect(files.has('xl/theme/theme1.xml')).toBe(false);
  });

  it('counts the parts it keeps against the reader limits', () => {
    const bytes = editPackage(fixture('hucre-unmodeled.xlsx'), files => {
      addPart(files, 'customXml/item1.xml', `<big>${'x'.repeat(2_000_000)}</big>`);
      addRelationship(
        files,
        'xl/workbook.xml',
        'rId90',
        `${RELS}/customXml`,
        '../customXml/item1.xml'
      );
    });
    let caught: unknown;
    try {
      Workbook.fromBuffer(bytes, { maxTotalBytes: 1_000_000, ...ALL_PARTS });
    } catch (error) {
      caught = error;
    }
    expect(isExcelBridgeError(caught) && caught.code).toBe('LIMIT_EXCEEDED');
    expect(
      Workbook.fromBuffer(bytes, {
        maxTotalBytes: 1_000_000,
        ...MODEL_PARTS,
      }).getSheetNames()
    ).toEqual(['Data', 'Pivot']);
  });

  it('keeps an absolute anchor in place and removes one pushed off the sheet', () => {
    const bytes = editPackage(fixture('hucre-unmodeled.xlsx'), files => {
      replaceIn(
        files,
        'xl/drawings/drawing1.xml',
        /(<xdr:twoCellAnchor>[\s\S]*?)<xdr:twoCellAnchor>/,
        '$1<xdr:twoCellAnchor editAs="absolute">'
      );
      replaceIn(
        files,
        'xl/drawings/drawing1.xml',
        /<xdr:row>22<\/xdr:row>/,
        '<xdr:row>1048570</xdr:row>'
      );
      replaceIn(
        files,
        'xl/drawings/drawing1.xml',
        /<xdr:row>27<\/xdr:row>/,
        '<xdr:row>1048575</xdr:row>'
      );
    });
    const drawing = text(
      roundTrip(bytes, workbook => workbook.insertRows('Data', 0, 10)),
      'xl/drawings/drawing1.xml'
    );
    expect(drawing).not.toContain('1048570');
    expect(drawing).toContain(`${marker('from', 8, 1)}${marker('to', 11, 4)}`);
  });

  it('keeps every part of an untouched package that has nothing to keep byte for byte', () => {
    const plain = new ExcelWriter().createWorkbookBuffer([{ data: [['a']] }]);
    const files = openPackage(Workbook.fromBuffer(plain, ALL_PARTS).toBuffer());
    expect([...files.keys()].sort()).toEqual([...openPackage(plain).keys()].sort());
  });
});

describe('renameSheetInFormula', () => {
  it('renames quoted and plain references, but not text, other workbooks or other sheets', () => {
    expect(
      renameSheetInFormula(
        `Data!A1+'Data'!B2+"Data!A1"+[1]Data!A1+OtherData!A1+data!C3+'It''s'!A1`,
        'data',
        "It's new"
      )
    ).toBe(
      `'It''s new'!A1+'It''s new'!B2+"Data!A1"+[1]Data!A1+OtherData!A1+'It''s new'!C3+'It''s'!A1`
    );
  });
});
