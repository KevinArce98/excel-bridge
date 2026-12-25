import { concatBytes } from '../core/bytes';
import {
  BLOCK_TYPE_BITS,
  CODE_LENGTH_ORDER,
  DISTANCE_COUNT_BITS,
  DISTANCE_SYMBOLS,
  END_OF_BLOCK,
  FIRST_LENGTH_SYMBOL,
  HEADER_COUNT_BITS,
  HEADER_LENGTH_BITS,
  LAST_BLOCK_BITS,
  LITERAL_COUNT_BITS,
  LITERAL_SYMBOLS,
  LONGEST_MATCH,
  LONGEST_MATCH_SYMBOL,
  MAX_CODE_BITS,
  MIN_HEADER_LENGTHS,
  REPEATS,
  REPEAT_PREVIOUS,
  REPEAT_ZERO,
  REPEAT_ZERO_LONG,
  SHORTEST_MATCH,
  WINDOW_BYTES,
  countByLength,
  fixedDistanceLengths,
  fixedLiteralLengths,
} from './huffman';

const WINDOW_MASK = 32_767;
const MAX_HASH_BITS = 16;
const HASH_MULTIPLIER = 0x9e3779b1;
const HASHED_BYTES = 4;
const GOOD_MATCH = 6;
const MAX_TRIES = 64;
const TRIES_AFTER_GOOD_MATCH = 8;
const NO_MATCH = 0;

const LITERALS = 256;
const TOKEN_LENGTH_BITS = 9;
const TOKEN_LENGTH_MASK = 511;
const BLOCK_TOKENS = 32_768;

const STORED_BLOCK = 0;
const FIXED_BLOCK = 1;
const DYNAMIC_BLOCK = 2;
const BLOCK_HEADER_BITS = 3;
const MAX_STORED_BYTES = 65_535;
const STORED_OVERHEAD_BYTES = 6;

const LENGTH_PRECISION = 2;
const DISTANCE_PRECISION = 1;

const MAX_HEADER_CODE_BITS = 7;

type MatchFinder = (position: number, longerThan: number) => number;

interface SymbolCounts {
  literals: Uint32Array;
  distances: Uint32Array;
  extraBits: number;
}

interface HeaderSymbol {
  symbol: number;
  extra: number;
  extraBits: number;
  repeats: number;
}

interface Encoding {
  bits: number;
  write(writer: BitWriter): void;
}

interface BlockEncoding extends Encoding {
  type: number;
}

class BitWriter {
  private length = 0;
  private pending = 0;
  private pendingBits = 0;

  constructor(private readonly output: Uint8Array) {}

  write(value: number, bits: number): void {
    this.pending |= value << this.pendingBits;
    this.pendingBits += bits;
    while (this.pendingBits >= 8) {
      this.output[this.length++] = this.pending;
      this.pending >>>= 8;
      this.pendingBits -= 8;
    }
  }

  alignToByte(): void {
    if (this.pendingBits > 0) this.write(0, 8 - this.pendingBits);
  }

  append(bytes: Uint8Array): void {
    this.output.set(bytes, this.length);
    this.length += bytes.length;
  }

  finish(): Uint8Array {
    this.alignToByte();
    return this.output.slice(0, this.length);
  }
}

const createMatchFinder = (bytes: Uint8Array): MatchFinder => {
  const hashBits = Math.min(MAX_HASH_BITS, 33 - Math.clz32(bytes.length));
  const newest = new Uint32Array(2 ** hashBits);
  const previous = new Uint32Array(Math.min(WINDOW_BYTES, bytes.length));
  const lastHashed = bytes.length - HASHED_BYTES;
  let nextToIndex = 0;

  const index = (position: number): void => {
    const key =
      bytes[position] |
      (bytes[position + 1] << 8) |
      (bytes[position + 2] << 16) |
      (bytes[position + 3] << 24);
    const hash = Math.imul(key, HASH_MULTIPLIER) >>> (32 - hashBits);
    previous[position & WINDOW_MASK] = newest[hash];
    newest[hash] = position;
  };

  return (position, longerThan) => {
    const limit = Math.min(LONGEST_MATCH, bytes.length - position);
    if (position > lastHashed || longerThan >= limit) return NO_MATCH;
    while (nextToIndex <= position) index(nextToIndex++);
    const oldest = Math.max(0, position - WINDOW_BYTES);
    let bestLength = longerThan;
    let bestDistance = 0;
    let candidate = previous[position & WINDOW_MASK];
    let tries = longerThan < GOOD_MATCH ? MAX_TRIES : TRIES_AFTER_GOOD_MATCH;
    for (; tries > 0 && candidate > oldest; tries--) {
      if (
        bytes[candidate + bestLength] === bytes[position + bestLength] &&
        bytes[candidate + bestLength - 1] === bytes[position + bestLength - 1]
      ) {
        let length = 0;
        while (length < limit && bytes[candidate + length] === bytes[position + length]) length++;
        if (length > bestLength) {
          bestLength = length;
          bestDistance = position - candidate;
          if (length === limit) break;
        }
      }
      candidate = previous[candidate & WINDOW_MASK];
    }
    return bestDistance === 0 ? NO_MATCH : (bestDistance << TOKEN_LENGTH_BITS) | bestLength;
  };
};

const extraBitsOf = (value: number, precision: number): number =>
  Math.max(0, 31 - Math.clz32(value) - precision);

const lowBits = (value: number, bits: number): number => value & ((1 << bits) - 1);

const lengthExtraBits = (length: number): number =>
  length === LONGEST_MATCH ? 0 : extraBitsOf(length - SHORTEST_MATCH, LENGTH_PRECISION);

const lengthSymbol = (length: number, extraBits: number): number =>
  length === LONGEST_MATCH
    ? LONGEST_MATCH_SYMBOL
    : FIRST_LENGTH_SYMBOL +
      (extraBits << LENGTH_PRECISION) +
      ((length - SHORTEST_MATCH) >>> extraBits);

const distanceSymbol = (distance: number, extraBits: number): number =>
  (extraBits << DISTANCE_PRECISION) + ((distance - 1) >>> extraBits);

const countSymbols = (tokens: Uint32Array): SymbolCounts => {
  const literals = new Uint32Array(LITERAL_SYMBOLS);
  const distances = new Uint32Array(DISTANCE_SYMBOLS);
  let extraBits = 0;
  for (let index = 0; index < tokens.length; index++) {
    const token = tokens[index];
    if (token < LITERALS) {
      literals[token]++;
      continue;
    }
    const length = token & TOKEN_LENGTH_MASK;
    const distance = token >>> TOKEN_LENGTH_BITS;
    const lengthExtra = lengthExtraBits(length);
    const distanceExtra = extraBitsOf(distance - 1, DISTANCE_PRECISION);
    literals[lengthSymbol(length, lengthExtra)]++;
    distances[distanceSymbol(distance, distanceExtra)]++;
    extraBits += lengthExtra + distanceExtra;
  }
  literals[END_OF_BLOCK] = 1;
  return { literals, distances, extraBits };
};

const leafDepths = (sortedWeights: number[]): number[] => {
  const leaves = sortedWeights.length;
  const root = 2 * leaves - 2;
  const weights = [...sortedWeights];
  const parents: number[] = [];
  let nextLeaf = 0;
  let nextBranch = leaves;
  const adoptLightest = (parent: number): number => {
    const takeBranch = nextLeaf === leaves || weights[nextBranch] < weights[nextLeaf];
    const child = takeBranch ? nextBranch++ : nextLeaf++;
    parents[child] = parent;
    return weights[child];
  };
  for (let parent = leaves; parent <= root; parent++) {
    weights[parent] = adoptLightest(parent) + adoptLightest(parent);
  }
  const depths: number[] = [];
  depths[root] = 0;
  for (let node = root - 1; node >= 0; node--) depths[node] = depths[parents[node]] + 1;
  return depths.slice(0, leaves);
};

const limitedDepthCounts = (depths: number[], maxBits: number): Uint32Array => {
  const counts = new Uint32Array(maxBits + 1);
  for (const depth of depths) counts[Math.min(depth, maxBits)]++;
  const claimed = counts.reduce((total, count, bits) => total + count * 2 ** (maxBits - bits), 0);
  for (let excess = claimed - 2 ** maxBits; excess > 0; excess--) {
    let bits = maxBits - 1;
    while (counts[bits] === 0) bits--;
    counts[bits]--;
    counts[bits + 1] += 2;
    counts[maxBits]--;
  }
  return counts;
};

const huffmanLengths = (frequencies: Uint32Array, maxBits: number): Uint8Array => {
  const lengths = new Uint8Array(frequencies.length);
  const rarestFirst = Array.from(frequencies.keys())
    .filter(symbol => frequencies[symbol] > 0)
    .sort((a, b) => frequencies[a] - frequencies[b]);
  if (rarestFirst.length < 2) {
    const first = Math.min(rarestFirst[0] ?? 0, frequencies.length - 2);
    return lengths.fill(1, first, first + 2);
  }
  const depths = leafDepths(rarestFirst.map(symbol => frequencies[symbol]));
  const counts = limitedDepthCounts(depths, maxBits);
  let bits = maxBits;
  for (const symbol of rarestFirst) {
    while (counts[bits] === 0) bits--;
    lengths[symbol] = bits;
    counts[bits]--;
  }
  return lengths;
};

const reverseBits = (value: number, bits: number): number => {
  let reversed = 0;
  for (let bit = 0; bit < bits; bit++) reversed = (reversed << 1) | ((value >>> bit) & 1);
  return reversed;
};

const canonicalCodes = (lengths: Uint8Array): Uint16Array => {
  const counts = countByLength(lengths).fill(0, 0, 1);
  const nextCodes = [0];
  for (let bits = 1; bits <= MAX_CODE_BITS; bits++) {
    nextCodes[bits] = (nextCodes[bits - 1] + counts[bits - 1]) << 1;
  }
  const codes = new Uint16Array(lengths.length);
  lengths.forEach((bits, symbol) => {
    codes[symbol] = reverseBits(nextCodes[bits]++, bits);
  });
  return codes;
};

const encodedBits = (frequencies: Uint32Array, lengths: Uint8Array): number =>
  frequencies.reduce((total, frequency, symbol) => total + frequency * lengths[symbol], 0);

const symbolBits = (
  counts: SymbolCounts,
  literalLengths: Uint8Array,
  distanceLengths: Uint8Array
): number =>
  encodedBits(counts.literals, literalLengths) +
  encodedBits(counts.distances, distanceLengths) +
  counts.extraBits;

const writeTokens = (
  writer: BitWriter,
  tokens: Uint32Array,
  literalLengths: Uint8Array,
  distanceLengths: Uint8Array
): void => {
  const literalCodes = canonicalCodes(literalLengths);
  const distanceCodes = canonicalCodes(distanceLengths);
  for (let index = 0; index < tokens.length; index++) {
    const token = tokens[index];
    if (token < LITERALS) {
      writer.write(literalCodes[token], literalLengths[token]);
      continue;
    }
    const length = token & TOKEN_LENGTH_MASK;
    const lengthExtra = lengthExtraBits(length);
    const lengthCode = lengthSymbol(length, lengthExtra);
    writer.write(literalCodes[lengthCode], literalLengths[lengthCode]);
    writer.write(lowBits(length - SHORTEST_MATCH, lengthExtra), lengthExtra);
    const distance = token >>> TOKEN_LENGTH_BITS;
    const distanceExtra = extraBitsOf(distance - 1, DISTANCE_PRECISION);
    const distanceCode = distanceSymbol(distance, distanceExtra);
    writer.write(distanceCodes[distanceCode], distanceLengths[distanceCode]);
    writer.write(lowBits(distance - 1, distanceExtra), distanceExtra);
  }
  writer.write(literalCodes[END_OF_BLOCK], literalLengths[END_OF_BLOCK]);
};

const storedEncoding = (bytes: Uint8Array): BlockEncoding => ({
  type: STORED_BLOCK,
  bits: bytes.length > MAX_STORED_BYTES ? Infinity : 8 * (bytes.length + STORED_OVERHEAD_BYTES),
  write(writer) {
    writer.alignToByte();
    writer.write(bytes.length, 16);
    writer.write(~bytes.length & 0xffff, 16);
    writer.append(bytes);
  },
});

const fixedEncoding = (tokens: Uint32Array, counts: SymbolCounts): BlockEncoding => {
  const literals = fixedLiteralLengths();
  const distances = fixedDistanceLengths();
  return {
    type: FIXED_BLOCK,
    bits: BLOCK_HEADER_BITS + symbolBits(counts, literals, distances),
    write: writer => writeTokens(writer, tokens, literals, distances),
  };
};

const withoutTrailingZeros = (lengths: Uint8Array, minimum: number): Uint8Array => {
  let used = lengths.length;
  while (used > minimum && lengths[used - 1] === 0) used--;
  return lengths.subarray(0, used);
};

const repeatSymbolsFor = (value: number, previous: number | undefined): number[] => {
  if (value === 0) return [REPEAT_ZERO_LONG, REPEAT_ZERO];
  return value === previous ? [REPEAT_PREVIOUS] : [];
};

const headerSymbolAt = (lengths: Uint8Array, start: number): HeaderSymbol => {
  const value = lengths[start];
  let end = start + 1;
  while (end < lengths.length && lengths[end] === value) end++;
  for (const symbol of repeatSymbolsFor(value, lengths[start - 1])) {
    const { extraBits, minimum } = REPEATS[symbol - REPEAT_PREVIOUS];
    const repeats = Math.min(end - start, minimum + 2 ** extraBits - 1);
    if (repeats >= minimum) return { symbol, extra: repeats - minimum, extraBits, repeats };
  }
  return { symbol: value, extra: 0, extraBits: 0, repeats: 1 };
};

const headerSymbols = (lengths: Uint8Array): HeaderSymbol[] => {
  const symbols: HeaderSymbol[] = [];
  for (let start = 0; start < lengths.length; start += symbols[symbols.length - 1].repeats) {
    symbols.push(headerSymbolAt(lengths, start));
  }
  return symbols;
};

const encodeCodeLengths = (literalLengths: Uint8Array, distanceLengths: Uint8Array): Encoding => {
  const literals = withoutTrailingZeros(literalLengths, FIRST_LENGTH_SYMBOL);
  const distances = withoutTrailingZeros(distanceLengths, 1);
  const symbols = headerSymbols(concatBytes([literals, distances]));
  const frequencies = new Uint32Array(CODE_LENGTH_ORDER.length);
  for (const { symbol } of symbols) frequencies[symbol]++;
  const lengths = huffmanLengths(frequencies, MAX_HEADER_CODE_BITS);
  const orderedLengths = withoutTrailingZeros(
    Uint8Array.from(CODE_LENGTH_ORDER, symbol => lengths[symbol]),
    MIN_HEADER_LENGTHS
  );
  return {
    bits:
      LITERAL_COUNT_BITS +
      DISTANCE_COUNT_BITS +
      HEADER_COUNT_BITS +
      HEADER_LENGTH_BITS * orderedLengths.length +
      encodedBits(frequencies, lengths) +
      symbols.reduce((total, { extraBits }) => total + extraBits, 0),
    write(writer) {
      writer.write(literals.length - FIRST_LENGTH_SYMBOL, LITERAL_COUNT_BITS);
      writer.write(distances.length - 1, DISTANCE_COUNT_BITS);
      writer.write(orderedLengths.length - MIN_HEADER_LENGTHS, HEADER_COUNT_BITS);
      for (const length of orderedLengths) writer.write(length, HEADER_LENGTH_BITS);
      const codes = canonicalCodes(lengths);
      for (const { symbol, extra, extraBits } of symbols) {
        writer.write(codes[symbol], lengths[symbol]);
        writer.write(extra, extraBits);
      }
    },
  };
};

const dynamicEncoding = (tokens: Uint32Array, counts: SymbolCounts): BlockEncoding => {
  const literals = huffmanLengths(counts.literals, MAX_CODE_BITS);
  const distances = huffmanLengths(counts.distances, MAX_CODE_BITS);
  const codeLengths = encodeCodeLengths(literals, distances);
  return {
    type: DYNAMIC_BLOCK,
    bits: BLOCK_HEADER_BITS + codeLengths.bits + symbolBits(counts, literals, distances),
    write(writer) {
      codeLengths.write(writer);
      writeTokens(writer, tokens, literals, distances);
    },
  };
};

const writeBlock = (
  writer: BitWriter,
  tokens: Uint32Array,
  bytes: Uint8Array,
  isLast: boolean
): void => {
  const counts = countSymbols(tokens);
  const cheapest = [
    fixedEncoding(tokens, counts),
    dynamicEncoding(tokens, counts),
    storedEncoding(bytes),
  ].reduce((best, encoding) => (encoding.bits < best.bits ? encoding : best));
  writer.write(isLast ? 1 : 0, LAST_BLOCK_BITS);
  writer.write(cheapest.type, BLOCK_TYPE_BITS);
  cheapest.write(writer);
};

export const deflate = (bytes: Uint8Array): Uint8Array => {
  const maxBlocks = Math.floor(bytes.length / BLOCK_TOKENS) + 1;
  const writer = new BitWriter(new Uint8Array(bytes.length + STORED_OVERHEAD_BYTES * maxBlocks));
  const findMatch = createMatchFinder(bytes);
  const tokens = new Uint32Array(Math.min(BLOCK_TOKENS, bytes.length));
  let tokenCount = 0;
  let blockStart = 0;
  let position = 0;
  let match = NO_MATCH;

  while (position < bytes.length) {
    if (tokenCount === BLOCK_TOKENS) {
      writeBlock(writer, tokens, bytes.subarray(blockStart, position), false);
      tokenCount = 0;
      blockStart = position;
    }
    if (match === NO_MATCH) match = findMatch(position, HASHED_BYTES - 1);
    const length = match & TOKEN_LENGTH_MASK;
    const longerMatch = match === NO_MATCH ? NO_MATCH : findMatch(position + 1, length);
    if (match === NO_MATCH || longerMatch !== NO_MATCH) {
      tokens[tokenCount++] = bytes[position++];
    } else {
      tokens[tokenCount++] = match;
      position += length;
    }
    match = longerMatch;
  }
  writeBlock(writer, tokens.subarray(0, tokenCount), bytes.subarray(blockStart), true);
  return writer.finish();
};
