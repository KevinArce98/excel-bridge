export const WINDOW_BYTES = 32_768;
export const SHORTEST_MATCH = 3;
export const LONGEST_MATCH = 258;

export const MAX_CODE_BITS = 15;
export const END_OF_BLOCK = 256;
export const FIRST_LENGTH_SYMBOL = 257;
export const LONGEST_MATCH_SYMBOL = 285;
export const LITERAL_SYMBOLS = 286;
export const DISTANCE_SYMBOLS = 30;
export const CODE_LENGTH_ORDER = [16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15];

export const LAST_BLOCK_BITS = 1;
export const BLOCK_TYPE_BITS = 2;
export const LITERAL_COUNT_BITS = 5;
export const DISTANCE_COUNT_BITS = 5;
export const HEADER_COUNT_BITS = 4;
export const HEADER_LENGTH_BITS = 3;
export const MIN_HEADER_LENGTHS = 4;

export const REPEAT_PREVIOUS = 16;
export const REPEAT_ZERO = 17;
export const REPEAT_ZERO_LONG = 18;
export const REPEATS = [
  { extraBits: 2, minimum: 3 },
  { extraBits: 3, minimum: 3 },
  { extraBits: 7, minimum: 11 },
];

export const countByLength = (lengths: Uint8Array): Uint16Array => {
  const counts = new Uint16Array(MAX_CODE_BITS + 1);
  for (const length of lengths) counts[length]++;
  return counts;
};

export const fixedLiteralLengths = (): Uint8Array =>
  new Uint8Array(288).fill(8).fill(9, 144, 256).fill(7, 256, 280);

export const fixedDistanceLengths = (): Uint8Array => new Uint8Array(32).fill(5);
