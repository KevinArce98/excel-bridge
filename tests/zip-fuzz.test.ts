import { describe, expect, it } from 'vitest';
import { constants, crc32, deflateRawSync, inflateRawSync } from 'node:zlib';
import { concatBytes } from '../src/core/bytes';
import { createCrc32 } from '../src/zip/crc32';
import { deflate } from '../src/zip/deflate';
import { createInflateStream, inflate } from '../src/zip/inflate';
import { makeRng } from './helpers/random-xml';
import type { Rng } from './helpers/random-xml';

const ROUND_TRIPS = 1200;
const DAMAGED_STREAMS = 6000;
const LARGEST_DAMAGED_OUTPUT = 65_536;
const EDGE_SIZES = [0, 1, 2, 3, 4, 257, 258, 259, 32_767, 32_768, 32_769, 65_535, 65_536, 65_537];
const STRATEGIES = [
  constants.Z_DEFAULT_STRATEGY,
  constants.Z_FILTERED,
  constants.Z_HUFFMAN_ONLY,
  constants.Z_RLE,
  constants.Z_FIXED,
];

const plain = (bytes: Uint8Array): Uint8Array => Uint8Array.from(bytes);

const randomBytes = (rng: Rng, size: number): Uint8Array => {
  const symbols = rng.pick([1, 2, 5, 30, 256]);
  const copies = rng.pick([0, 0.02, 0.2]);
  const bytes = new Uint8Array(size);
  let written = 0;
  while (written < size) {
    if (written > 0 && rng.chance(copies)) {
      const distance = rng.int(1, Math.min(written, 40_000));
      const end = Math.min(size, written + rng.int(3, 400));
      for (; written < end; written++) bytes[written] = bytes[written - distance];
    } else {
      bytes[written++] = rng.int(0, symbols - 1) * 7;
    }
  }
  return bytes;
};

const randomSize = (rng: Rng, largest: number): number =>
  rng.chance(0.2)
    ? Math.min(largest, rng.pick(EDGE_SIZES))
    : rng.int(0, rng.pick([40, 2000, largest]));

const compressedByZlib = (rng: Rng, bytes: Uint8Array): Uint8Array =>
  plain(
    deflateRawSync(bytes, {
      level: rng.int(0, 9),
      strategy: rng.pick(STRATEGIES),
      memLevel: rng.int(1, 9),
    })
  );

const inflateInChunks = (rng: Rng, bytes: Uint8Array): Uint8Array => {
  const largestChunk = rng.pick([1, 50, 400, 70_000]);
  const stream = createInflateStream('part');
  const output: Uint8Array[] = [];
  let start = 0;
  while (start < bytes.length) {
    const end = start + rng.int(1, bytes.length > 20_000 ? 70_000 : largestChunk);
    output.push(...stream.push(bytes.subarray(start, end)));
    start = end;
  }
  output.push(...stream.finish());
  return concatBytes(output);
};

const outcomeOf = (read: () => Uint8Array): string => {
  try {
    return Buffer.from(read()).toString('latin1');
  } catch {
    return 'rejected';
  }
};

const isSame = (actual: Uint8Array, expected: Uint8Array): boolean =>
  Buffer.compare(actual, expected) === 0;

describe('DEFLATE code against node:zlib', () => {
  it('writes streams that node:zlib and its own readers restore', () => {
    const rng = makeRng(20261225);
    const ownCrc32 = createCrc32();
    for (let run = 0; run < ROUND_TRIPS; run++) {
      const bytes = randomBytes(rng, EDGE_SIZES[run] ?? randomSize(rng, 90_000));
      const compressed = deflate(bytes);
      const label = `run ${run}, ${bytes.length} bytes`;

      expect(isSame(inflateRawSync(compressed), bytes), label).toBe(true);
      expect(isSame(inflate('part', compressed, bytes.length), bytes), label).toBe(true);
      expect(isSame(inflateInChunks(rng, compressed), bytes), label).toBe(true);
      expect(ownCrc32(bytes), label).toBe(crc32(bytes));
    }
  });

  it('reads what node:zlib writes at every level and strategy', () => {
    const rng = makeRng(1951);
    for (let run = 0; run < ROUND_TRIPS; run++) {
      const bytes = randomBytes(rng, randomSize(rng, 90_000));
      const compressed = compressedByZlib(rng, bytes);
      const label = `run ${run}, ${bytes.length} bytes`;

      expect(isSame(inflate('part', compressed, bytes.length), bytes), label).toBe(true);
      expect(isSame(inflateInChunks(rng, compressed), bytes), label).toBe(true);
    }
  });

  it('accepts and rejects damaged streams exactly as node:zlib does', () => {
    const rng = makeRng(404);
    let rejected = 0;
    for (let run = 0; run < DAMAGED_STREAMS; run++) {
      const damaged = compressedByZlib(rng, randomBytes(rng, rng.int(1, 3000)));
      for (let flips = rng.int(0, 3); flips > 0; flips--) {
        damaged[rng.int(0, damaged.length - 1)] ^= 1 << rng.int(0, 7);
      }
      const input = rng.chance(0.3) ? damaged.slice(0, rng.int(1, damaged.length)) : damaged;
      const expected = outcomeOf(() =>
        inflateRawSync(input, { maxOutputLength: LARGEST_DAMAGED_OUTPUT })
      );
      if (expected === 'rejected') rejected++;

      expect(
        outcomeOf(() => inflate('part', input, LARGEST_DAMAGED_OUTPUT)) === expected,
        `one-shot, run ${run}`
      ).toBe(true);
      expect(
        outcomeOf(() => {
          const output = inflateInChunks(rng, input);
          if (output.length > LARGEST_DAMAGED_OUTPUT) throw new Error('over the limit');
          return output;
        }) === expected,
        `stream, run ${run}`
      ).toBe(true);
    }
    expect(rejected).toBeGreaterThan(DAMAGED_STREAMS / 10);
    expect(rejected).toBeLessThan((DAMAGED_STREAMS * 9) / 10);
  });
});
