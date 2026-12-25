import { concatBytes } from '../core/bytes';
import type { ExcelBridgeError } from '../core/errors';
import { invalidZip } from './format';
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
  SHORTEST_MATCH,
  WINDOW_BYTES,
  countByLength,
  fixedDistanceLengths,
  fixedLiteralLengths,
} from './huffman';

const OUTPUT_CHUNK_BYTES = 65_536;
const LONGEST_HEADER_BYTES = 320;

const LITERAL = 0x100;
const RANGE = 0x200;
const BLOCK_END = 0x400;
const CODE_BITS_MASK = 15;
const EXTRA_BITS_SHIFT = 4;
const EXTRA_BITS_MASK = 15;
const VALUE_SHIFT = 16;

interface CodeTables {
  literals: Int32Array;
  distances: Int32Array;
}

interface InflateState {
  entryName: string;
  input: DataView;
  inputBits: number;
  bitPosition: number;
  output: Uint8Array;
  outputLimit: number;
  written: number;
  step: ((state: InflateState) => void) | undefined;
  isLastBlock: boolean;
  storedBytes: number;
  tables: CodeTables | undefined;
  fixedTables: CodeTables | undefined;
}

const corrupt = ({ entryName }: InflateState, detail: string): ExcelBridgeError =>
  invalidZip(`cannot inflate ${entryName}: ${detail}`);

const rangeEntry = (first: number, index: number, splitBits: number): number => {
  const split = 1 << splitBits;
  const extraBits = Math.max(0, (index >> splitBits) - 1);
  const offset = index < split ? index : (split + (index & (split - 1))) << extraBits;
  return ((first + offset) << VALUE_SHIFT) | RANGE | (extraBits << EXTRA_BITS_SHIFT);
};

const literalEntry = (symbol: number): number => {
  if (symbol < END_OF_BLOCK) return (symbol << VALUE_SHIFT) | LITERAL;
  if (symbol === END_OF_BLOCK) return BLOCK_END;
  if (symbol === LONGEST_MATCH_SYMBOL) return (LONGEST_MATCH << VALUE_SHIFT) | RANGE;
  return symbol < LITERAL_SYMBOLS ? rangeEntry(SHORTEST_MATCH, symbol - FIRST_LENGTH_SYMBOL, 2) : 0;
};

const distanceEntry = (symbol: number): number =>
  symbol < DISTANCE_SYMBOLS ? rangeEntry(1, symbol, 1) : 0;

const codeLengthEntry = (symbol: number): number => symbol << VALUE_SHIFT;

const nextReversedCode = (code: number, highestBit: number): number => {
  let bit = highestBit;
  let next = code;
  while (next & bit) {
    next ^= bit;
    bit >>= 1;
  }
  return next | bit;
};

const orderByLength = (lengths: Uint8Array, counts: Uint16Array): Uint16Array => {
  const slots = new Uint16Array(MAX_CODE_BITS + 1);
  for (let length = 1; length < MAX_CODE_BITS; length++) {
    slots[length + 1] = slots[length] + counts[length];
  }
  const symbols = new Uint16Array(lengths.length);
  for (let symbol = 0; symbol < lengths.length; symbol++) {
    if (lengths[symbol] > 0) symbols[slots[lengths[symbol]]++] = symbol;
  }
  return symbols;
};

const buildTable = (
  state: InflateState,
  lengths: Uint8Array,
  entryOf: (symbol: number) => number,
  acceptsSingleCode: boolean
): Int32Array => {
  const counts = countByLength(lengths);
  const symbols = orderByLength(lengths, counts);
  let longest = MAX_CODE_BITS;
  while (longest > 0 && counts[longest] === 0) longest--;

  const table = new Int32Array(1 << longest);
  let freeCodes = 1;
  let code = 0;
  let index = 0;
  for (let length = 1; length <= longest; length++) {
    const highestBit = 1 << (length - 1);
    table.copyWithin(highestBit, 0, highestBit);
    freeCodes = freeCodes * 2 - counts[length];
    if (freeCodes < 0) throw corrupt(state, 'over-subscribed code');
    for (const end = index + counts[length]; index < end; index++) {
      table[code] = entryOf(symbols[index]) | length;
      code = nextReversedCode(code, highestBit);
    }
  }
  if (freeCodes > 0 && !(acceptsSingleCode && longest <= 1))
    throw corrupt(state, 'incomplete code');
  return table;
};

const bitsAt = (input: DataView, bitPosition: number): number =>
  input.getUint32((bitPosition / 8) | 0, true) >>> (bitPosition & 7);

const takeBits = (state: InflateState, count: number): number => {
  const value = bitsAt(state.input, state.bitPosition) & ((1 << count) - 1);
  state.bitPosition += count;
  return value;
};

const copyStored = (state: InflateState): void => {
  const { input, output, written } = state;
  const position = state.bitPosition / 8;
  const available = state.inputBits / 8 - position;
  const count = Math.min(state.storedBytes, available, output.length - written);
  if (count === 0 && state.storedBytes > 0) throw corrupt(state, 'more output than expected');
  output.set(new Uint8Array(input.buffer, input.byteOffset + position, count), written);
  state.bitPosition += count * 8;
  state.written += count;
  state.storedBytes -= count;
  if (state.storedBytes === 0) closeBlock(state);
};

const decodeSymbols = (state: InflateState): void => {
  const { input, inputBits, output, outputLimit } = state;
  const { literals, distances } = state.tables as CodeTables;
  const literalMask = literals.length - 1;
  const distanceMask = distances.length - 1;
  let { bitPosition, written } = state;

  while (bitPosition < inputBits && written <= outputLimit) {
    const bits = bitsAt(input, bitPosition);
    const symbol = literals[bits & literalMask];
    const symbolBits = symbol & CODE_BITS_MASK;
    bitPosition += symbolBits;
    if (symbol & LITERAL) {
      output[written++] = symbol >>> VALUE_SHIFT;
      continue;
    }
    if (symbol & BLOCK_END) {
      closeBlock(state);
      break;
    }
    if (!(symbol & RANGE)) throw corrupt(state, 'unknown literal or length code');

    const lengthBits = (symbol >>> EXTRA_BITS_SHIFT) & EXTRA_BITS_MASK;
    const length = (symbol >>> VALUE_SHIFT) + ((bits >>> symbolBits) & ((1 << lengthBits) - 1));
    bitPosition += lengthBits;

    const range = distances[bitsAt(input, bitPosition) & distanceMask];
    if (!(range & RANGE)) throw corrupt(state, 'unknown distance code');
    bitPosition += range & CODE_BITS_MASK;
    const distanceBits = (range >>> EXTRA_BITS_SHIFT) & EXTRA_BITS_MASK;
    const distance =
      (range >>> VALUE_SHIFT) + (bitsAt(input, bitPosition) & ((1 << distanceBits) - 1));
    bitPosition += distanceBits;

    if (distance > written) throw corrupt(state, 'distance beyond the window');
    for (const end = written + length; written < end; written++) {
      output[written] = output[written - distance];
    }
  }

  state.bitPosition = bitPosition;
  state.written = written;
};

const openStored = (state: InflateState): void => {
  state.bitPosition = Math.ceil(state.bitPosition / 8) * 8;
  state.storedBytes = takeBits(state, 16);
  if (takeBits(state, 16) !== (~state.storedBytes & 0xffff)) {
    throw corrupt(state, 'stored length does not match its complement');
  }
  if (state.storedBytes === 0) closeBlock(state);
  else state.step = copyStored;
};

const openFixed = (state: InflateState): void => {
  state.fixedTables ??= {
    literals: buildTable(state, fixedLiteralLengths(), literalEntry, false),
    distances: buildTable(state, fixedDistanceLengths(), distanceEntry, false),
  };
  state.tables = state.fixedTables;
  state.step = decodeSymbols;
};

const readCodeLengths = (state: InflateState, count: number): Uint8Array => {
  const orderedCount = takeBits(state, HEADER_COUNT_BITS) + MIN_HEADER_LENGTHS;
  const tableLengths = new Uint8Array(CODE_LENGTH_ORDER.length);
  for (let index = 0; index < orderedCount; index++) {
    tableLengths[CODE_LENGTH_ORDER[index]] = takeBits(state, HEADER_LENGTH_BITS);
  }
  const table = buildTable(state, tableLengths, codeLengthEntry, false);
  const lengths = new Uint8Array(count);
  for (let index = 0; index < count;) {
    const entry = table[bitsAt(state.input, state.bitPosition) & (table.length - 1)];
    const symbol = entry >>> VALUE_SHIFT;
    state.bitPosition += entry & CODE_BITS_MASK;
    if (symbol < REPEAT_PREVIOUS) {
      lengths[index++] = symbol;
      continue;
    }
    const repeatsPrevious = symbol === REPEAT_PREVIOUS;
    if (repeatsPrevious && index === 0) throw corrupt(state, 'no code length to repeat');
    const repeated = repeatsPrevious ? lengths[index - 1] : 0;
    const { extraBits, minimum } = REPEATS[symbol - REPEAT_PREVIOUS];
    const times = takeBits(state, extraBits) + minimum;
    if (index + times > count) throw corrupt(state, 'too many code lengths');
    lengths.fill(repeated, index, index + times);
    index += times;
  }
  return lengths;
};

const openDynamic = (state: InflateState): void => {
  const literalCodes = takeBits(state, LITERAL_COUNT_BITS) + FIRST_LENGTH_SYMBOL;
  const distanceCodes = takeBits(state, DISTANCE_COUNT_BITS) + 1;
  if (literalCodes > LITERAL_SYMBOLS || distanceCodes > DISTANCE_SYMBOLS) {
    throw corrupt(state, 'too many length or distance codes');
  }
  const lengths = readCodeLengths(state, literalCodes + distanceCodes);
  if (lengths[END_OF_BLOCK] === 0) throw corrupt(state, 'no end-of-block code');
  state.tables = {
    literals: buildTable(state, lengths.subarray(0, literalCodes), literalEntry, true),
    distances: buildTable(state, lengths.subarray(literalCodes), distanceEntry, true),
  };
  state.step = decodeSymbols;
};

const openBlock = (state: InflateState): void => {
  state.isLastBlock = takeBits(state, LAST_BLOCK_BITS) === 1;
  const open = [openStored, openFixed, openDynamic][takeBits(state, BLOCK_TYPE_BITS)];
  if (!open) throw corrupt(state, 'unknown block type');
  open(state);
};

const closeBlock = (state: InflateState): void => {
  state.step = state.isLastBlock ? undefined : openBlock;
};

const createState = (entryName: string, output: Uint8Array, outputLimit: number): InflateState => ({
  entryName,
  input: new DataView(new ArrayBuffer(0)),
  inputBits: 0,
  bitPosition: 0,
  output,
  outputLimit,
  written: 0,
  step: openBlock,
  isLastBlock: false,
  storedBytes: 0,
  tables: undefined,
  fixedTables: undefined,
});

const unreadInput = ({ input, bitPosition }: InflateState): Uint8Array => {
  const position = Math.floor(bitPosition / 8);
  return new Uint8Array(input.buffer, input.byteOffset + position, input.byteLength - position);
};

const feed = (state: InflateState, bytes: Uint8Array): void => {
  state.input = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  state.inputBits = Math.max(0, bytes.length - LONGEST_HEADER_BYTES) * 8;
  state.bitPosition %= 8;
};

const feedLast = (state: InflateState): void => {
  const rest = unreadInput(state);
  const padded = new Uint8Array(rest.length + LONGEST_HEADER_BYTES);
  padded.set(rest);
  feed(state, padded);
};

const advance = (state: InflateState): void => {
  while (state.step && state.bitPosition < state.inputBits && state.written <= state.outputLimit) {
    state.step(state);
  }
  if (state.written > state.output.length) throw corrupt(state, 'more output than expected');
};

const assertComplete = (state: InflateState): void => {
  if (state.step || state.bitPosition > state.inputBits) {
    throw corrupt(state, 'unexpected end of data');
  }
};

export const inflate = (entryName: string, bytes: Uint8Array, declaredSize: number): Uint8Array => {
  if (bytes.length === 0) return new Uint8Array(0);
  const output = new Uint8Array(declaredSize);
  const state = createState(entryName, output, declaredSize);
  feed(state, bytes);
  advance(state);
  if (state.step) {
    feedLast(state);
    advance(state);
    assertComplete(state);
  }
  return state.written === declaredSize ? output : output.slice(0, state.written);
};

interface InflateStream {
  push(chunk: Uint8Array): Generator<Uint8Array>;
  finish(): Generator<Uint8Array>;
}

export const createInflateStream = (entryName: string): InflateStream => {
  const outputLimit = WINDOW_BYTES + OUTPUT_CHUNK_BYTES;
  const output = new Uint8Array(outputLimit + LONGEST_MATCH);
  const state = createState(entryName, output, outputLimit);
  let emitted = 0;
  let isEmpty = true;

  const takeOutput = (): Uint8Array => {
    const chunk = output.slice(emitted, state.written);
    emitted = state.written;
    return chunk;
  };

  const slideWindow = (): void => {
    output.copyWithin(0, state.written - WINDOW_BYTES, state.written);
    state.written = WINDOW_BYTES;
    emitted = WINDOW_BYTES;
  };

  const drain = function* (): Generator<Uint8Array> {
    advance(state);
    while (state.written > outputLimit) {
      yield takeOutput();
      slideWindow();
      advance(state);
    }
    if (state.written > emitted) yield takeOutput();
  };

  return {
    push(chunk) {
      isEmpty &&= chunk.length === 0;
      if (state.step) feed(state, concatBytes([unreadInput(state), chunk]));
      return drain();
    },
    *finish() {
      if (isEmpty || !state.step) return;
      feedLast(state);
      yield* drain();
      assertComplete(state);
    },
  };
};
