import { describe, expect, it } from 'vitest';
import { strFromU8, strToU8, unzipSync } from 'fflate';
import { XMLValidator } from 'fast-xml-parser';
import {
  ExcelReader,
  ExcelWriter,
  Workbook,
  createExcelWorkbookStream,
  image,
  parseExcel,
  readImages,
  streamToBuffer,
} from '../src';
import type { ParsedImage, ReadImagesPart } from '../src';
import { REL_NS, SPREADSHEET_NS, buildXlsx } from './helpers/xlsx';

const OFFICE_REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const DRAWING_NS = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const DRAWINGML_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const DRAWING_TYPE = `${OFFICE_REL_NS}/drawing`;
const IMAGE_TYPE = `${OFFICE_REL_NS}/image`;

const png = Uint8Array.from([
  0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13, 0x49, 0x48, 0x44, 0x52, 0, 0, 0, 40,
  0, 0, 0, 30, 8, 2, 0, 0, 0, 0, 0, 0, 0,
]);
const gif = Uint8Array.from([
  0x47, 0x49, 0x46, 0x38, 0x39, 0x61, 0x03, 0x00, 0x02, 0x00, 0x00, 0x00, 0x00, 0x2c, 0x00, 0x00,
  0x00, 0x00, 0x01, 0x00, 0x01, 0x00, 0x00, 0x02, 0x02, 0x44, 0x01, 0x00, 0x3b,
]);
const jpeg = Uint8Array.from([
  0xff, 0xd8, 0xff, 0xe0, 0x00, 0x04, 0x00, 0x00, 0xff, 0xc0, 0x00, 0x0b, 0x08, 0x00, 0x05, 0x00,
  0x07, 0x01, 0x01, 0x11, 0x00, 0xff, 0xd9,
]);
const emf = Uint8Array.from([1, 0, 0, 0, 0x6c, 0, 0, 0, 9, 9, 9, 9]);

const readWithImages = (bytes: Uint8Array) =>
  new ExcelReader({ images: readImages() }).parseFromBuffer(bytes);

const imagesOf = (bytes: Uint8Array, sheet = 0) => readWithImages(bytes).sheets[sheet].images;

const anchor = (col: number, row: number, colOffset = 0, rowOffset = 0) => ({
  col,
  row,
  colOffset,
  rowOffset,
});

const marker = (tag: string, col: number, row: number, colOff = 0, rowOff = 0) =>
  `<xdr:${tag}><xdr:col>${col}</xdr:col><xdr:colOff>${colOff}</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>${rowOff}</xdr:rowOff></xdr:${tag}>`;

const relationships = (entries: Array<[string, string, string, string?]>) =>
  strToU8(
    `<?xml version="1.0"?><Relationships xmlns="${REL_NS}">${entries
      .map(
        ([id, type, target, mode]) =>
          `<Relationship Id="${id}" Type="${type}" Target="${target}"${mode ? ` TargetMode="${mode}"` : ''}/>`
      )
      .join('')}</Relationships>`
  );

const contentTypes = (defaults: string) =>
  strToU8(
    `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">${defaults}<Override PartName="/xl/media/override.bin" ContentType="image/x-custom"/></Types>`
  );

const foreignBook = (
  drawing: string,
  media: Record<string, Uint8Array>,
  drawingRelationships: Array<[string, string, string, string?]>
) =>
  buildXlsx(
    `<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><drawing xmlns:r="${OFFICE_REL_NS}" r:id="rId9"/>`,
    {
      '[Content_Types].xml': contentTypes(
        '<Default Extension="jpg" ContentType="image/jpeg"/><Default Extension="PNG" ContentType="image/png"/><Default Extension="emf" ContentType="image/x-emf"/>'
      ),
      'xl/worksheets/_rels/sheet1.xml.rels': relationships([
        ['rId1', `${OFFICE_REL_NS}/hyperlink`, 'https://example.com', 'External'],
        ['rId9', DRAWING_TYPE, '../drawings/drawing7.xml'],
      ]),
      'xl/drawings/drawing7.xml': strToU8(drawing),
      'xl/drawings/_rels/drawing7.xml.rels': relationships(drawingRelationships),
      ...Object.fromEntries(Object.entries(media).map(([path, data]) => [path, data])),
    }
  );

const picture = (embed: string, properties = 'id="2" name="Picture 1"', extent = '') =>
  `<xdr:pic><xdr:nvPicPr><xdr:cNvPr ${properties}><a:extLst><a:ext uri="{x}"/></a:extLst></xdr:cNvPr><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip xmlns:r="${OFFICE_REL_NS}" ${embed} cstate="print"><a:extLst><a:ext uri="{y}"/></a:extLst></a:blip><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="1" y="2"/>${extent}</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>`;

const excelDrawing = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="${DRAWING_NS}" xmlns:a="${DRAWINGML_NS}">
<xdr:twoCellAnchor editAs="oneCell">${marker('from', 1, 2, 190500, 95250)}${marker('to', 4, 9, 0, 47625)}${picture('r:embed="rId1"', 'id="2" name="Logo" descr="Company &amp; logo"', '<a:ext cx="1905000" cy="952500"/>')}<xdr:clientData/></xdr:twoCellAnchor>
<xdr:oneCellAnchor>${marker('from', 0, 12)}<xdr:ext cx="381000" cy="285750"/>${picture('r:embed="rId2"', 'id="3" name=""')}<xdr:clientData/></xdr:oneCellAnchor>
<xdr:twoCellAnchor>${marker('from', 6, 0)}${marker('to', 6, 0, 9525, 9525)}${picture('r:embed="rId3"', 'id="4" name="Picture 1"')}<xdr:clientData/></xdr:twoCellAnchor>
<xdr:twoCellAnchor>${marker('from', 7, 0)}${marker('to', 9, 3)}<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="4" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>
<xdr:twoCellAnchor>${marker('from', 7, 5)}${marker('to', 9, 8)}<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="5" name="Shape"/><xdr:cNvSpPr/></xdr:nvSpPr></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>
<xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="9525" cy="9525"/>${picture('r:embed="rId1"')}<xdr:clientData/></xdr:absoluteAnchor>
<xdr:twoCellAnchor>${marker('from', 1, 20)}${marker('to', 2, 22)}${picture('r:link="rId4"')}<xdr:clientData/></xdr:twoCellAnchor>
<xdr:twoCellAnchor>${marker('from', 1, 30)}${marker('to', 2, 32)}${picture('r:embed="rId5"')}<xdr:clientData/></xdr:twoCellAnchor>
<xdr:twoCellAnchor>${marker('from', 1, 40)}${marker('to', 2, 42)}${picture('r:embed="rId404"')}<xdr:clientData/></xdr:twoCellAnchor>
<xdr:twoCellAnchor>${marker('from', 16384, 0)}${marker('to', 16385, 2)}${picture('r:embed="rId1"')}<xdr:clientData/></xdr:twoCellAnchor>
<xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col></xdr:from>${marker('to', 2, 2)}${picture('r:embed="rId1"')}<xdr:clientData/></xdr:twoCellAnchor>
<xdr:oneCellAnchor>${marker('from', 3, 50)}<xdr:ext cx="190500" cy="190500"/>${picture('r:embed="rId6"', 'id="9" name="Picture 1"')}<xdr:clientData/></xdr:oneCellAnchor>
</xdr:wsDr>`;

const excelMedia = {
  'xl/media/image1.jpg': jpeg,
  'xl/media/image2.PNG': png,
  'xl/media/image3.emf': emf,
  'xl/media/override.bin': gif,
};

const excelRelationships: Array<[string, string, string, string?]> = [
  ['rId1', IMAGE_TYPE, '../media/image1.jpg'],
  ['rId2', IMAGE_TYPE, '/xl/media/image2.PNG'],
  ['rId3', IMAGE_TYPE, '../media/image3.emf'],
  ['rId4', IMAGE_TYPE, 'https://example.com/remote.png', 'External'],
  ['rId5', IMAGE_TYPE, '../media/missing.png'],
  ['rId6', IMAGE_TYPE, '../media/override.bin'],
];

describe('reading images', () => {
  it('returns images only when asked with readImages()', () => {
    const bytes = new ExcelWriter().createWorkbookBuffer([
      { data: [['a']], images: [image(png, 'B2')] },
    ]);
    expect(parseExcel(bytes).sheets[0].images).toBeUndefined();
    expect(new ExcelReader().parseFromBuffer(bytes).sheets[0].images).toBeUndefined();
    expect(parseExcel(bytes, { images: readImages() }).sheets[0].images).toHaveLength(1);
  });

  it('rejects an images option that readImages() did not make', () => {
    expect(() => new ExcelReader({ images: true as unknown as ReadImagesPart })).toThrow(
      expect.objectContaining({ code: 'INVALID_INPUT' })
    );
    expect(() => new ExcelReader({ images: null as unknown as ReadImagesPart })).toThrow(
      /readImages\(\)/
    );
  });

  it('reads back what image() wrote, sheet by sheet', () => {
    const bytes = new ExcelWriter().createWorkbookBuffer([
      {
        data: [['first']],
        images: [
          image(png, 'A1', { name: 'Logo', description: 'Company logo' }),
          image(jpeg, 'D2:H14'),
        ],
        options: { name: 'One' },
      },
      { data: [['no images']], options: { name: 'Two' } },
      { data: [['third']], images: [image(gif, 'C3', { width: 30, height: 20 })] },
    ]);
    const { sheets } = readWithImages(bytes);

    expect(sheets[0].images).toEqual<ParsedImage[]>([
      {
        data: png,
        extension: 'png',
        contentType: 'image/png',
        range: 'A1',
        from: anchor(0, 0),
        width: 40,
        height: 30,
        name: 'Logo',
        description: 'Company logo',
      },
      {
        data: jpeg,
        extension: 'jpeg',
        contentType: 'image/jpeg',
        range: 'D2:H14',
        from: anchor(3, 1),
        to: anchor(8, 14),
        width: 7,
        height: 5,
        name: 'Picture 2',
      },
    ]);
    expect(sheets[1].images).toBeUndefined();
    expect(sheets[2].images).toEqual([
      expect.objectContaining({ data: gif, extension: 'gif', range: 'C3', width: 30, height: 20 }),
    ]);
  });

  it('reads the streaming writer output', async () => {
    const bytes = await streamToBuffer(
      createExcelWorkbookStream([{ rows: [['a']], images: [image(png, 'B2:C3')] }])
    );
    expect(imagesOf(bytes)).toEqual([
      expect.objectContaining({ range: 'B2:C3', from: anchor(1, 1), to: anchor(3, 3) }),
    ]);
  });

  it('reads pictures from a drawing saved by Excel and skips charts, shapes and links', () => {
    const bytes = foreignBook(excelDrawing, excelMedia, excelRelationships);
    expect(imagesOf(bytes)).toEqual<ParsedImage[]>([
      {
        data: jpeg,
        extension: 'jpeg',
        contentType: 'image/jpeg',
        range: 'B3:D10',
        from: anchor(1, 2, 20, 10),
        to: anchor(4, 9, 0, 5),
        width: 200,
        height: 100,
        name: 'Logo',
        description: 'Company & logo',
      },
      {
        data: png,
        extension: 'png',
        contentType: 'image/png',
        range: 'A13',
        from: anchor(0, 12),
        width: 40,
        height: 30,
      },
      {
        data: emf,
        extension: 'emf',
        contentType: 'image/x-emf',
        range: 'G1',
        from: anchor(6, 0),
        to: anchor(6, 0, 1, 1),
        name: 'Picture 1',
      },
      {
        data: gif,
        extension: 'bin',
        contentType: 'image/x-custom',
        range: 'D51',
        from: anchor(3, 50),
        width: 20,
        height: 20,
        name: 'Picture 1',
      },
    ]);
  });

  it('reads a drawing in the default namespace and a drawing without relationships', () => {
    const plain = `<wsDr xmlns="${DRAWING_NS}" xmlns:a="${DRAWINGML_NS}"><oneCellAnchor><from><col>2</col><colOff>0</colOff><row>3</row><rowOff>0</rowOff></from><ext cx="95250" cy="95250"/><pic><nvPicPr><cNvPr id="1" name="P"/></nvPicPr><blipFill><a:blip xmlns:r="${OFFICE_REL_NS}" r:embed="rId1"/></blipFill></pic></oneCellAnchor></wsDr>`;
    const bytes = foreignBook(plain, { 'xl/media/image1.jpg': jpeg }, [
      ['rId1', IMAGE_TYPE, '../media/image1.jpg'],
    ]);
    expect(imagesOf(bytes)).toEqual([
      expect.objectContaining({ range: 'C4', width: 10, height: 10, name: 'P' }),
    ]);

    const orphan = foreignBook(plain, {}, []);
    expect(imagesOf(orphan)).toBeUndefined();
  });

  it('ignores a malformed drawing and a sheet whose drawing part is missing', () => {
    expect(imagesOf(foreignBook('<xdr:wsDr', excelMedia, excelRelationships))).toBeUndefined();
    const withoutDrawing = buildXlsx('<sheetData/>', {
      'xl/worksheets/_rels/sheet1.xml.rels': relationships([
        ['rId1', DRAWING_TYPE, '../drawings/none.xml'],
      ]),
    });
    expect(imagesOf(withoutDrawing)).toBeUndefined();
  });

  it('counts drawings and media against the reader limits', () => {
    const bytes = foreignBook(
      excelDrawing,
      { ...excelMedia, 'xl/media/image1.jpg': new Uint8Array(5000) },
      excelRelationships
    );
    expect(() =>
      new ExcelReader({ images: readImages(), maxPartBytes: 4096 }).parseFromBuffer(bytes)
    ).toThrow(expect.objectContaining({ code: 'LIMIT_EXCEEDED', limit: 'maxPartBytes' }));
    expect(new ExcelReader({ maxPartBytes: 4096 }).parseFromBuffer(bytes).sheets).toHaveLength(1);
  });
});

describe('Workbook keeps images', () => {
  const written = () =>
    new ExcelWriter().createWorkbookBuffer([
      {
        data: [['first']],
        images: [
          image(png, 'A1', { name: 'Logo', description: 'Company logo' }),
          image(jpeg, 'D2:H14'),
        ],
        options: { name: 'One' },
      },
      {
        data: [['third']],
        images: [image(gif, 'C3', { width: 30, height: 20 })],
        options: { name: 'Two' },
      },
    ]);

  const normalised = (bytes: Uint8Array) =>
    readWithImages(bytes).sheets.map(sheet =>
      (sheet.images ?? []).map(({ name: _name, ...rest }) => rest)
    );

  it('saves the images it loaded, with their placement, name and description', () => {
    const original = written();
    const saved = Workbook.fromBuffer(original).toBuffer();
    expect(readWithImages(saved).sheets.map(sheet => sheet.images)).toEqual(
      readWithImages(original).sheets.map(sheet => sheet.images)
    );
    const files = unzipSync(saved);
    for (const path of Object.keys(files).filter(name => name.endsWith('.xml'))) {
      expect(XMLValidator.validate(strFromU8(files[path]))).toBe(true);
    }
  });

  it('keeps pictures from foreign drawings, including offsets and formats the writer cannot detect', () => {
    const original = foreignBook(excelDrawing, excelMedia, excelRelationships);
    const saved = Workbook.fromBuffer(original).toBuffer();
    expect(normalised(saved)).toEqual(normalised(original));
    expect(strFromU8(unzipSync(saved)['[Content_Types].xml'])).toContain(
      '<Default Extension="emf" ContentType="image/x-emf"/>'
    );
  });

  it('keeps images through fromFile, sheet renames and edits, and drops them with their sheet', async () => {
    const workbook = await Workbook.fromFile(new File([written() as BlobPart], 'book.xlsx'));
    workbook.renameSheet('One', 'Renamed');
    workbook.setCellValue('Renamed', 5, 5, 'edited');
    workbook.removeSheet('Two');
    workbook.addSheet('Fresh', [['x']]);
    const sheets = readWithImages(workbook.toBuffer()).sheets;
    expect(sheets.map(sheet => [sheet.name, sheet.images?.length ?? 0])).toEqual([
      ['Renamed', 2],
      ['Fresh', 0],
    ]);
  });

  it('writes no drawing for a workbook without images', () => {
    const bytes = new ExcelWriter().createWorkbookBuffer([{ data: [['a']] }]);
    const saved = Workbook.fromBuffer(bytes).toBuffer();
    expect(Object.keys(unzipSync(saved)).some(path => path.includes('drawing'))).toBe(false);
  });

  it('reads the images of a workbook without a sheet relationships part', () => {
    const bytes = buildXlsx(
      `<sheetData/><drawing xmlns:r="${OFFICE_REL_NS}" r:id="rId1"/>`,
      {},
      { styles: `<styleSheet xmlns="${SPREADSHEET_NS}"/>` }
    );
    expect(Workbook.fromBuffer(bytes).toBuffer()).toBeInstanceOf(Uint8Array);
  });
});
