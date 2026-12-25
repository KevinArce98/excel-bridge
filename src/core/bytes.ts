const LONE_SURROGATES = /\p{Surrogate}/gu;
const LEADING_BYTE_ORDER_MARK = /^\ufeff/;

export const readUint16 = (bytes: Uint8Array, offset: number): number =>
  bytes[offset] | (bytes[offset + 1] << 8);

export const readUint32 = (bytes: Uint8Array, offset: number): number =>
  (readUint16(bytes, offset) | (readUint16(bytes, offset + 2) << 16)) >>> 0;

export const readUint64 = (bytes: Uint8Array, offset: number): number =>
  readUint32(bytes, offset) + readUint32(bytes, offset + 4) * 0x100000000;

export const concatBytes = (chunks: Uint8Array[]): Uint8Array => {
  const joined = new Uint8Array(chunks.reduce((total, chunk) => total + chunk.length, 0));
  let offset = 0;
  for (const chunk of chunks) {
    joined.set(chunk, offset);
    offset += chunk.length;
  }
  return joined;
};

export const decodeLatin1 = (bytes: Uint8Array): string =>
  Array.from(bytes, byte => String.fromCharCode(byte)).join('');

const encodeWithoutTextEncoder = (text: string): Uint8Array => {
  const escaped = encodeURIComponent(text.replace(LONE_SURROGATES, '\ufffd'));
  const bytes = escaped.match(/%..|[^%]/g) ?? [];
  return Uint8Array.from(bytes, byte =>
    byte.length > 1 ? parseInt(byte.slice(1), 16) : byte.charCodeAt(0)
  );
};

const decodeWithoutTextDecoder = (bytes: Uint8Array): string => {
  const escaped = Array.from(bytes, byte => `%${byte.toString(16).padStart(2, '0')}`).join('');
  try {
    return decodeURIComponent(escaped).replace(LEADING_BYTE_ORDER_MARK, '');
  } catch {
    return decodeLatin1(bytes);
  }
};

export const encodeUtf8 = (text: string): Uint8Array =>
  typeof TextEncoder === 'undefined'
    ? encodeWithoutTextEncoder(text)
    : new TextEncoder().encode(text);

export const decodeUtf8 = (bytes: Uint8Array): string =>
  typeof TextDecoder === 'undefined'
    ? decodeWithoutTextDecoder(bytes)
    : new TextDecoder().decode(bytes);
