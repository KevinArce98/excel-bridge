export type Crc32 = (bytes: Uint8Array, previous?: number) => number;

const createTable = (): Uint32Array =>
  Uint32Array.from({ length: 256 }, (_, index) => {
    let value = index;
    for (let bit = 0; bit < 8; bit++) value = value & 1 ? 0xedb88320 ^ (value >>> 1) : value >>> 1;
    return value;
  });

export const createCrc32 = (): Crc32 => {
  const table = createTable();
  return (bytes, previous = 0) => {
    let crc = ~previous;
    for (let index = 0; index < bytes.length; index++) {
      crc = table[(crc ^ bytes[index]) & 0xff] ^ (crc >>> 8);
    }
    return ~crc >>> 0;
  };
};
