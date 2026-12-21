import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

export const ODS_MIMETYPE = 'application/vnd.oasis.opendocument.spreadsheet';

const NAMESPACES = [
  'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"',
  'xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"',
  'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"',
  'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"',
  'xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"',
  'xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0"',
  'xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"',
  'xmlns:dc="http://purl.org/dc/elements/1.1/"',
  'xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0"',
  'xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0"',
  'xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2"',
  'xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0"',
  'xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0"',
  'xmlns:xlink="http://www.w3.org/1999/xlink"',
].join(' ');

export interface OdsParts {
  automaticStyles?: string;
  fontFaces?: string;
  body: string;
  styles?: string;
  settings?: string;
  meta?: string;
  manifest?: string;
  extra?: Record<string, string>;
}

export const LIBREOFFICE_AUTOMATIC_STYLES =
  '<style:style style:name="co1" style:family="table-column"><style:table-column-properties fo:break-before="auto" style:column-width="0.889in"/></style:style>' +
  '<style:style style:name="ro1" style:family="table-row"><style:table-row-properties style:row-height="0.178in" fo:break-before="auto" style:use-optimal-row-height="true"/></style:style>' +
  '<style:style style:name="ta1" style:family="table" style:master-page-name="Default"><style:table-properties table:display="true" style:writing-mode="lr-tb"/></style:style>';

export const LIBREOFFICE_STYLES =
  '<office:font-face-decls><style:font-face style:name="Liberation Sans" svg:font-family="&apos;Liberation Sans&apos;" style:font-family-generic="swiss"/></office:font-face-decls>' +
  '<office:styles><style:default-style style:family="table-cell"><style:paragraph-properties style:tab-stop-distance="0.5in"/><style:text-properties style:font-name="Liberation Sans" fo:font-size="10pt"/></style:default-style>' +
  '<number:number-style style:name="N0"><number:number number:min-integer-digits="1"/></number:number-style>' +
  '<style:style style:name="Default" style:family="table-cell"/>' +
  '<style:style style:name="Heading" style:family="table-cell" style:parent-style-name="Default"><style:text-properties fo:color="#000000" fo:font-size="24pt" fo:font-style="normal" fo:font-weight="bold"/></style:style>' +
  '<style:style style:name="Heading_20_1" style:display-name="Heading 1" style:family="table-cell" style:parent-style-name="Heading"><style:text-properties fo:font-size="18pt"/></style:style>' +
  '<style:style style:name="Good" style:family="table-cell" style:parent-style-name="Default"><style:table-cell-properties fo:background-color="#ccffcc"/><style:text-properties fo:color="#006600"/></style:style>' +
  '</office:styles>';

export const contentXml = (parts: Pick<OdsParts, 'automaticStyles' | 'fontFaces' | 'body'>) =>
  `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${NAMESPACES} office:version="1.3">` +
  `<office:font-face-decls>${parts.fontFaces ?? ''}</office:font-face-decls>` +
  `<office:automatic-styles>${LIBREOFFICE_AUTOMATIC_STYLES}${parts.automaticStyles ?? ''}</office:automatic-styles>` +
  `<office:body><office:spreadsheet>${parts.body}</office:spreadsheet></office:body></office:document-content>`;

export const stylesXml = (inner = LIBREOFFICE_STYLES) =>
  `<?xml version="1.0" encoding="UTF-8"?><office:document-styles ${NAMESPACES} office:version="1.3">${inner}</office:document-styles>`;

export const settingsXml = (tables: string, activeTable = 'Sheet1') =>
  `<?xml version="1.0" encoding="UTF-8"?><office:document-settings ${NAMESPACES} office:version="1.3"><office:settings>` +
  `<config:config-item-set config:name="ooo:view-settings"><config:config-item config:name="VisibleAreaTop" config:type="int">0</config:config-item>` +
  `<config:config-item-map-indexed config:name="Views"><config:config-item-map-entry><config:config-item config:name="ViewId" config:type="string">view1</config:config-item>` +
  `<config:config-item-map-named config:name="Tables">${tables}</config:config-item-map-named>` +
  `<config:config-item config:name="ActiveTable" config:type="string">${activeTable}</config:config-item></config:config-item-map-entry></config:config-item-map-indexed></config:config-item-set>` +
  `<config:config-item-set config:name="ooo:configuration-settings"><config:config-item config:name="ShowGrid" config:type="boolean">true</config:config-item></config:config-item-set>` +
  `</office:settings></office:document-settings>`;

export const frozenTable = (name: string, rows: number, columns: number) =>
  `<config:config-item-map-entry config:name="${name}">` +
  `<config:config-item config:name="CursorPositionX" config:type="int">0</config:config-item>` +
  `<config:config-item config:name="HorizontalSplitMode" config:type="short">${columns ? 2 : 0}</config:config-item>` +
  `<config:config-item config:name="VerticalSplitMode" config:type="short">${rows ? 2 : 0}</config:config-item>` +
  `<config:config-item config:name="HorizontalSplitPosition" config:type="int">${columns}</config:config-item>` +
  `<config:config-item config:name="VerticalSplitPosition" config:type="int">${rows}</config:config-item>` +
  `</config:config-item-map-entry>`;

export const metaXml = (inner: string) =>
  `<?xml version="1.0" encoding="UTF-8"?><office:document-meta ${NAMESPACES} office:version="1.3"><office:meta>${inner}</office:meta></office:document-meta>`;

const MANIFEST =
  '<?xml version="1.0" encoding="UTF-8"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">' +
  `<manifest:file-entry manifest:full-path="/" manifest:version="1.3" manifest:media-type="${ODS_MIMETYPE}"/>` +
  '<manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/></manifest:manifest>';

export const LIBREOFFICE_TAIL =
  '<table:table-row table:style-name="ro1" table:number-rows-repeated="1048570"><table:table-cell table:number-columns-repeated="16384"/></table:table-row>';

export const table = (
  name: string,
  rows: string,
  columns = '<table:table-column table:style-name="co1" table:number-columns-repeated="16384" table:default-cell-style-name="Default"/>'
) => `<table:table table:name="${name}" table:style-name="ta1">${columns}${rows}</table:table>`;

export const row = (cells: string, attributes = 'table:style-name="ro1"') =>
  `<table:table-row ${attributes}>${cells}</table:table-row>`;

export const float = (value: number | string, attributes = '') =>
  `<table:table-cell office:value-type="float" office:value="${value}" calcext:value-type="float"${attributes ? ` ${attributes}` : ''}><text:p>${value}</text:p></table:table-cell>`;

export const text = (value: string, attributes = '') =>
  `<table:table-cell office:value-type="string" calcext:value-type="string"${attributes ? ` ${attributes}` : ''}><text:p>${value}</text:p></table:table-cell>`;

export const empty = (repeat = 1, attributes = '') =>
  `<table:table-cell${repeat > 1 ? ` table:number-columns-repeated="${repeat}"` : ''}${attributes ? ` ${attributes}` : ''}/>`;

export const buildOds = (parts: OdsParts): Uint8Array =>
  zipSync({
    mimetype: [strToU8(ODS_MIMETYPE), { level: 0 }],
    'META-INF/manifest.xml': strToU8(parts.manifest ?? MANIFEST),
    'content.xml': strToU8(contentXml(parts)),
    'styles.xml': strToU8(stylesXml(parts.styles)),
    ...(parts.settings ? { 'settings.xml': strToU8(parts.settings) } : {}),
    ...(parts.meta ? { 'meta.xml': strToU8(parts.meta) } : {}),
    ...Object.fromEntries(
      Object.entries(parts.extra ?? {}).map(([path, value]) => [path, strToU8(value)])
    ),
  });

export const odsPart = (bytes: Uint8Array, path: string): string =>
  strFromU8(unzipSync(bytes)[path]);

export const odsFiles = (bytes: Uint8Array): Record<string, string> =>
  Object.fromEntries(
    Object.entries(unzipSync(bytes)).map(([path, content]) => [path, strFromU8(content)])
  );
