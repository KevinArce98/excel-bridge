const INVALID_XML_CHARACTERS = /[\x00-\x08\x0B\x0C\x0E-\x1F￾￿]/g;

export const escapeXml = (text: string): string =>
  text
    .replace(INVALID_XML_CHARACTERS, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');

export const escapeXmlAttr = (text: string): string => escapeXml(text).replace(/"/g, '&quot;');

const LITERAL_ESCAPE_PREFIX = /_(?=x[0-9A-Fa-f]{4}_)/g;

export const escapeCellText = (text: string): string =>
  escapeXml(text).replace(LITERAL_ESCAPE_PREFIX, '_x005F_').replace(/\r/g, '_x000D_');
