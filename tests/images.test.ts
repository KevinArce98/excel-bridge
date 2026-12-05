import { describe, it, expect } from 'vitest';
import { strFromU8, unzipSync, zlibSync } from 'fflate';
import { XMLValidator } from 'fast-xml-parser';
import { ExcelWriter, createExcelWorkbookStream, image, parseExcel, streamToBuffer } from '../src';

const crcTable = Array.from({ length: 256 }, (_, n) => {
  let c = n;
  for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
  return c >>> 0;
});
const crc32 = (bytes: Uint8Array) => {
  let crc = 0xffffffff;
  for (const byte of bytes) crc = crcTable[(crc ^ byte) & 0xff] ^ (crc >>> 8);
  return (crc ^ 0xffffffff) >>> 0;
};
const uint32 = (value: number) => [
  (value >>> 24) & 0xff,
  (value >>> 16) & 0xff,
  (value >>> 8) & 0xff,
  value & 0xff,
];
const chunk = (type: string, data: number[]) => {
  const typed = [...type].map(character => character.charCodeAt(0)).concat(data);
  return [...uint32(data.length), ...typed, ...uint32(crc32(Uint8Array.from(typed)))];
};
const png = (width: number, height: number) => {
  const raw = new Uint8Array(height * (1 + width * 3));
  return Uint8Array.from([
    0x89,
    0x50,
    0x4e,
    0x47,
    0x0d,
    0x0a,
    0x1a,
    0x0a,
    ...chunk('IHDR', [...uint32(width), ...uint32(height), 8, 2, 0, 0, 0]),
    ...chunk('IDAT', [...zlibSync(raw)]),
    ...chunk('IEND', []),
  ]);
};
const gif = Uint8Array.from([
  0x47, 0x49, 0x46, 0x38, 0x39, 0x61, 0x03, 0x00, 0x02, 0x00, 0x00, 0x00, 0x00, 0x2c, 0x00, 0x00,
  0x00, 0x00, 0x01, 0x00, 0x01, 0x00, 0x00, 0x02, 0x02, 0x44, 0x01, 0x00, 0x3b,
]);
const jpeg = Uint8Array.from([
  0xff, 0xd8, 0xff, 0xe0, 0x00, 0x04, 0x00, 0x00, 0xff, 0xc0, 0x00, 0x0b, 0x08, 0x00, 0x05, 0x00,
  0x07, 0x01, 0x01, 0x11, 0x00, 0xff, 0xd9,
]);

const entries = (bytes: Uint8Array) => unzipSync(bytes);
const text = (bytes: Uint8Array, path: string) => strFromU8(entries(bytes)[path]);

describe('image()', () => {
  it('reads the size of PNG, GIF and JPEG bytes', () => {
    expect(image(png(4, 3), 'A1')).toMatchObject({ extension: 'png', contentType: 'image/png' });
    expect(image(gif, 'A1').anchorXml(1, 'rId1')).toContain('cx="28575" cy="19050"');
    expect(image(jpeg, 'A1').anchorXml(1, 'rId1')).toContain('cx="66675" cy="47625"');
    expect(image(png(4, 3).buffer, 'A1').anchorXml(1, 'rId1')).toContain('cx="38100" cy="28575"');
  });

  it('rejects other bytes and bad sizes', () => {
    expect(() => image(new Uint8Array([1, 2, 3]), 'A1')).toThrow(/PNG, JPEG or GIF/);
    expect(() => image(png(2, 2), 'A1', { width: 0 })).toThrow(/width/);
    expect(() => image(png(2, 2), 'nope')).toThrow(/Invalid range/);
  });
});

describe('writing images', () => {
  const logo = png(40, 20);

  it('adds media, drawing parts, relationships and content types', () => {
    const bytes = new ExcelWriter().createWorkbookBuffer([
      {
        data: [['Report']],
        hyperlinks: [{ range: 'A1', url: 'https://example.com' }],
        images: [
          image(logo, 'C2', { name: 'Logo', description: 'Company "logo" & mark' }),
          image(gif, 'B5:D8'),
        ],
      },
      { data: [['no images']] },
      { data: [['x']], images: [image(jpeg, 'A1')] },
    ]);
    const files = entries(bytes);

    expect(files['xl/media/image1.png']).toEqual(logo);
    expect(files['xl/media/image2.gif']).toEqual(gif);
    expect(files['xl/media/image3.jpeg']).toEqual(jpeg);
    expect(Object.keys(files).filter(path => path.startsWith('xl/drawings/drawing'))).toEqual([
      'xl/drawings/drawing1.xml',
      'xl/drawings/drawing2.xml',
    ]);

    const sheet1 = text(bytes, 'xl/worksheets/sheet1.xml');
    expect(sheet1).toContain('<drawing r:id="rId2"/>');
    expect(sheet1.indexOf('<hyperlinks>')).toBeLessThan(sheet1.indexOf('<drawing'));
    expect(text(bytes, 'xl/worksheets/_rels/sheet1.xml.rels')).toContain(
      'Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"'
    );
    expect(text(bytes, 'xl/worksheets/sheet2.xml')).not.toContain('<drawing');
    expect(text(bytes, 'xl/worksheets/sheet3.xml')).toContain('<drawing r:id="rId1"/>');
    expect(text(bytes, 'xl/drawings/_rels/drawing1.xml.rels')).toContain(
      'Target="../media/image2.gif"'
    );

    const drawing = text(bytes, 'xl/drawings/drawing1.xml');
    expect(drawing).toContain('<xdr:oneCellAnchor><xdr:from><xdr:col>2</xdr:col>');
    expect(drawing).toContain('descr="Company &quot;logo&quot; &amp; mark"');
    expect(drawing).toContain(
      '<xdr:to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row>'
    );

    const types = text(bytes, '[Content_Types].xml');
    for (const fragment of [
      '<Default Extension="png" ContentType="image/png"/>',
      '<Default Extension="gif" ContentType="image/gif"/>',
      '<Default Extension="jpeg" ContentType="image/jpeg"/>',
      '<Override PartName="/xl/drawings/drawing2.xml"',
    ]) {
      expect(types).toContain(fragment);
    }

    for (const [path, content] of Object.entries(files)) {
      if (/\.(xml|rels)$/.test(path)) {
        expect(XMLValidator.validate(strFromU8(content)), path).toBe(true);
      }
    }
    expect(parseExcel(bytes).sheets.map(sheet => sheet.data[0][0].value)).toEqual([
      'Report',
      'no images',
      'x',
    ]);
  });

  it('rejects entries not made with image()', () => {
    expect(() =>
      new ExcelWriter().createWorkbookBuffer([{ data: [], images: [{ data: logo } as never] }])
    ).toThrow(/image\(\)/);
  });

  it('writes the same package from the streaming writer', async () => {
    const bytes = await streamToBuffer(
      createExcelWorkbookStream([{ rows: [['a']], images: [image(logo, 'B2')] }])
    );
    const files = entries(bytes);

    expect(files['xl/media/image1.png']).toEqual(logo);
    expect(text(bytes, 'xl/worksheets/sheet1.xml')).toContain('<drawing r:id="rId1"/>');
    expect(text(bytes, '[Content_Types].xml')).toContain('/xl/drawings/drawing1.xml');
    expect(parseExcel(bytes).sheets[0].data[0][0].value).toBe('a');
  });
});
