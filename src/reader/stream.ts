import { isDateNumFmtId } from '../core/date-utils';
import { ExcelBridgeError, invalidInput, limitExceeded } from '../core/errors';
import { relationshipIdOf, resolvePartPath } from '../core/package-paths';
import { isRowHeight } from '../core/row-height';
import { MAX_OUTLINE_LEVEL } from '../core/sheet-setup';
import type { ParsedBorder } from '../core/borders';
import type { CellStyle } from '../core/types';
import { padRow, parseCell, rowIndexOf, sharedStringOf, toArray } from './cells';
import type { DateContext, SharedFormulaMaster, SharedString } from './cells';
import { scanElements } from './element-scanner';
import { isFlag } from './sheet-parts';
import type { ReadStreamStylesPart } from './stream-styles';
import { parseXml } from './xml';
import type { XmlTree } from './xml';
import {
  decodeText,
  inflateChunks,
  inflateEntry,
  readText,
  readZipDirectory,
  sourceOf,
} from './zip-source';
import type { ByteSource } from './zip-source';
import type { ZipEntry } from '../zip/directory';
import { chunkQueue, localEntries } from './zip-stream';
import type { LocalEntry } from './zip-stream';
import type { ParsedCell } from './index';

export interface StreamSheetRowsOptions {
  sheet?: string | number;
  maxPartBytes?: number;
  maxTotalBytes?: number;
  styles?: ReadStreamStylesPart;
  rowLayout?: boolean;
}

export type StyledCell = ParsedCell & { style?: CellStyle<ParsedBorder> };

export interface StreamedRow<Cell extends ParsedCell = ParsedCell> {
  index: number;
  cells: Cell[];
  height?: number;
  hidden?: boolean;
  outlineLevel?: number;
}

type StreamInput =
  | Uint8Array
  | ArrayBuffer
  | Blob
  | ReadableStream<Uint8Array>
  | AsyncIterable<Uint8Array>;

type OneWayInput = ReadableStream<Uint8Array> | AsyncIterable<Uint8Array>;

interface StreamLimits {
  maxPartBytes: number;
  maxTotalBytes: number;
}

interface SheetContext {
  path: string;
  sharedStrings: SharedString[];
  dates: DateContext;
  styleOf?: (styleIndex: number) => CellStyle<ParsedBorder> | undefined;
  rowLayout?: boolean;
}

interface HeldPart {
  method: number;
  chunks: Uint8Array[];
  bytes: number;
}

const DEFAULT_LIMITS: StreamLimits = { maxPartBytes: 268_435_456, maxTotalBytes: 536_870_912 };

const WORKBOOK_PATH = 'xl/workbook.xml';
const RELATIONSHIPS_PATH = 'xl/_rels/workbook.xml.rels';
const STYLES_PATH = 'xl/styles.xml';
const SHARED_STRINGS_PATH = 'xl/sharedStrings.xml';
const THEME_PATH = 'xl/theme/theme1.xml';

const callerErrors = new WeakSet<object>();

const callerError = (message: string): ExcelBridgeError => {
  const error = invalidInput(message);
  callerErrors.add(error);
  return error;
};

const resolveLimits = (options?: StreamSheetRowsOptions): StreamLimits => {
  const limits = { ...DEFAULT_LIMITS };
  for (const name of Object.keys(limits) as (keyof StreamLimits)[]) {
    const value = options?.[name];
    if (value === undefined) continue;
    if (!(typeof value === 'number' && value > 0)) {
      throw invalidInput(`${name} must be a number above 0, or Infinity`);
    }
    limits[name] = value;
  }
  return limits;
};

const checkOptions = (options?: StreamSheetRowsOptions): ReadStreamStylesPart | undefined => {
  const sheet = options?.sheet;
  if (
    !(sheet === undefined || typeof sheet === 'string') &&
    !(typeof sheet === 'number' && Number.isInteger(sheet) && sheet >= 0)
  ) {
    throw invalidInput('sheet must be a sheet name or an index of 0 or more');
  }
  const rowLayout = options?.rowLayout;
  if (rowLayout !== undefined && typeof rowLayout !== 'boolean') {
    throw invalidInput('rowLayout must be true or false');
  }
  const styles = options?.styles;
  if (styles !== undefined && styles?.kind !== 'readStreamStyles') {
    throw invalidInput('Create styles with readStreamStyles() from excel-bridge');
  }
  return styles;
};

const rowLayoutOf = (row: XmlTree | undefined): Omit<StreamedRow, 'index' | 'cells'> => {
  const height = Number(row?.ht);
  const outlineLevel = Number(row?.outlineLevel);
  return {
    ...(isFlag(row?.customHeight) && isRowHeight(height) ? { height } : {}),
    ...(isFlag(row?.hidden) ? { hidden: true } : {}),
    ...(Number.isInteger(outlineLevel) && outlineLevel > 0 && outlineLevel <= MAX_OUTLINE_LEVEL
      ? { outlineLevel }
      : {}),
  };
};

const failureCode = (error: unknown) =>
  error instanceof ExcelBridgeError && error.code !== 'INVALID_INPUT' ? error.code : 'INVALID_FILE';

const wrapFailure = (error: unknown): ExcelBridgeError =>
  callerErrors.has(error as object)
    ? (error as ExcelBridgeError)
    : new ExcelBridgeError(
        failureCode(error),
        `Failed to stream Excel file: ${error instanceof Error ? error.message : 'Unknown error'}`,
        { cause: error, limit: error instanceof ExcelBridgeError ? error.limit : undefined }
      );

const parsePart = (name: string, xml: string): XmlTree => {
  try {
    return parseXml(xml);
  } catch (error) {
    throw new ExcelBridgeError(failureCode(error), `${name}: ${(error as Error).message}`, {
      cause: error,
    });
  }
};

const dateStylesOf = (styles: XmlTree | undefined): Set<number> => {
  const styleSheet = styles?.styleSheet;
  const customFormats: Record<number, string> = {};
  for (const format of toArray(styleSheet?.numFmts?.numFmt)) {
    if (format?.numFmtId !== undefined && format.formatCode !== undefined) {
      customFormats[Number(format.numFmtId)] = String(format.formatCode);
    }
  }
  const dateStyles = new Set<number>();
  toArray(styleSheet?.cellXfs?.xf).forEach((xf: XmlTree, index) => {
    const numFmtId = xf?.numFmtId !== undefined ? Number(xf.numFmtId) : 0;
    if (isDateNumFmtId(numFmtId, customFormats)) dateStyles.add(index);
  });
  return dateStyles;
};

const relationshipsOf = (relationships: XmlTree | undefined): XmlTree[] =>
  toArray(relationships?.Relationships?.Relationship);

const relationshipPaths = (relationships: XmlTree | undefined, type?: RegExp): Set<string> =>
  new Set(
    relationshipsOf(relationships)
      .filter(relationship => !type || type.test(String(relationship?.Type ?? '')))
      .map(relationship => resolvePartPath('xl', String(relationship?.Target ?? '')))
  );

const selectSheet = (
  workbook: XmlTree | undefined,
  relationships: XmlTree | undefined,
  wanted: string | number | undefined
): { path: string; date1904: boolean } => {
  if (!workbook?.workbook)
    throw new ExcelBridgeError('INVALID_FILE', 'Invalid Excel file structure');
  const sheets = toArray(workbook.workbook.sheets?.sheet) as XmlTree[];
  const names = sheets.map((sheet, index) => String(sheet?.name ?? `Sheet${index + 1}`));
  const position = typeof wanted === 'string' ? names.indexOf(wanted) : (wanted ?? 0);
  if (position < 0 || position >= sheets.length) {
    const asked = typeof wanted === 'string' ? `"${wanted}"` : String(wanted);
    throw callerError(
      `Sheet ${asked} is not in the workbook. Sheets: ${names.map(name => `"${name}"`).join(', ')}`
    );
  }

  const sheet = sheets[position];
  const id = relationshipIdOf(sheet);
  const target = relationshipsOf(relationships).find(
    relationship => relationship?.Id !== undefined && String(relationship.Id) === id
  )?.Target;
  const workbookProperties = workbook.workbook.workbookPr;
  return {
    path:
      target !== undefined
        ? resolvePartPath('xl', String(target))
        : `xl/worksheets/sheet${sheet.sheetId ?? position + 1}.xml`,
    date1904: workbookProperties?.date1904 === '1' || workbookProperties?.date1904 === 'true',
  };
};

const readSharedStrings = async (
  name: string,
  inflated: AsyncIterable<Uint8Array>,
  maxPartBytes: number
): Promise<SharedString[]> => {
  const strings: SharedString[] = [];
  for await (const element of scanElements(decodeText(inflated), 'si', 'sst', maxPartBytes)) {
    strings.push(sharedStringOf(parsePart(name, element).si));
  }
  return strings;
};

async function* rowsOf(
  inflated: AsyncIterable<Uint8Array>,
  context: SheetContext,
  maxPartBytes: number
): AsyncGenerator<StreamedRow<StyledCell>> {
  const sharedFormulas = new Map<string, SharedFormulaMaster>();
  let previousRow = -1;

  for await (const element of scanElements(
    decodeText(inflated),
    'row',
    'sheetData',
    maxPartBytes
  )) {
    const row = parsePart(context.path, element).row;
    const index = rowIndexOf(row, previousRow);
    previousRow = index;

    const cells: StyledCell[] = [];
    let previousColumn = -1;
    for (const cell of toArray(row?.c)) {
      const parsed: StyledCell = parseCell(
        cell,
        index,
        previousColumn,
        context.sharedStrings,
        context.dates,
        sharedFormulas
      );
      const style = cell?.s === undefined ? undefined : context.styleOf?.(Number(cell.s));
      if (style) parsed.style = style;
      previousColumn = parsed.columnIndex;
      cells[previousColumn] = parsed;
    }
    const layout = context.rowLayout ? rowLayoutOf(row) : {};
    if (cells.length === 0 && Object.keys(layout).length === 0) continue;
    padRow(cells, index);
    yield { index, cells, ...layout };
  }
}

const readEntryPart = async (
  source: ByteSource,
  entry: ZipEntry | undefined,
  maxPartBytes: number
): Promise<XmlTree | undefined> =>
  entry
    ? parsePart(entry.name, await readText(entry.name, inflateEntry(source, entry), maxPartBytes))
    : undefined;

export async function* streamRowsFromSource(
  source: ByteSource,
  options?: StreamSheetRowsOptions
): AsyncGenerator<StreamedRow<StyledCell>, void, undefined> {
  const { maxPartBytes } = resolveLimits(options);
  const stylePart = checkOptions(options);

  try {
    const entries = await readZipDirectory(source);
    const workbook = await readEntryPart(source, entries.get(WORKBOOK_PATH), maxPartBytes);
    selectSheet(workbook, undefined, options?.sheet);
    const relationships = await readEntryPart(
      source,
      entries.get(RELATIONSHIPS_PATH),
      maxPartBytes
    );
    const { path, date1904 } = selectSheet(workbook, relationships, options?.sheet);
    const entry = entries.get(path);
    if (!entry)
      throw new ExcelBridgeError('INVALID_FILE', `Invalid Excel file: ${path} is missing`);

    const styles = await readEntryPart(source, entries.get(STYLES_PATH), maxPartBytes);
    const stringsEntry = entries.get(SHARED_STRINGS_PATH);
    const sharedStrings = stringsEntry
      ? await readSharedStrings(stringsEntry.name, inflateEntry(source, stringsEntry), maxPartBytes)
      : [];
    const themeEntry = stylePart ? entries.get(THEME_PATH) : undefined;
    const themeXml = themeEntry
      ? await readText(themeEntry.name, inflateEntry(source, themeEntry), maxPartBytes)
      : undefined;

    yield* rowsOf(
      inflateEntry(source, entry),
      {
        path,
        sharedStrings,
        dates: { dateStyles: dateStylesOf(styles), date1904 },
        styleOf: stylePart?.prepare(styles, themeXml),
        rowLayout: options?.rowLayout,
      },
      maxPartBytes
    );
  } catch (error) {
    throw wrapFailure(error);
  }
}

async function* entryChunks(entry: LocalEntry): AsyncGenerator<Uint8Array> {
  for (let chunk = await entry.read(); chunk; chunk = await entry.read()) yield chunk;
}

const looksLikeSheet = (name: string): boolean =>
  name.startsWith('xl/') && name.endsWith('.xml') && !name.includes('_rels/');

export async function* streamRowsFromChunks(
  chunks: AsyncIterator<Uint8Array>,
  options?: StreamSheetRowsOptions
): AsyncGenerator<StreamedRow<StyledCell>, void, undefined> {
  const { maxPartBytes, maxTotalBytes } = resolveLimits(options);
  const stylePart = checkOptions(options);

  let workbook: XmlTree | undefined;
  let relationships: XmlTree | undefined;
  let styles: XmlTree | undefined;
  let themeXml: string | undefined;
  let dateStyles: Set<number> | undefined;
  let sharedStrings: SharedString[] | undefined;
  let target: { path: string; date1904: boolean } | undefined;
  const held = new Map<string, HeldPart>();
  let heldBytes = 0;

  const readWhole = async (entry: LocalEntry): Promise<XmlTree> =>
    parsePart(
      entry.name,
      await readText(
        entry.name,
        inflateChunks(entry.name, entry.method, entryChunks(entry)),
        maxPartBytes
      )
    );

  const awaits = (path: string): boolean => {
    const listed = relationshipPaths(relationships);
    return !listed.has(STYLES_PATH) || listed.has(path);
  };

  const ready = (): boolean =>
    (sharedStrings !== undefined || !awaits(SHARED_STRINGS_PATH)) &&
    (dateStyles !== undefined || !awaits(STYLES_PATH)) &&
    (!stylePart || themeXml !== undefined || !awaits(THEME_PATH));

  const isCandidate = (name: string): boolean => {
    if (target) return name === target.path;
    if (relationships) return relationshipPaths(relationships, /sheet$/i).has(name);
    return looksLikeSheet(name);
  };

  const release = (name: string): void => {
    heldBytes -= held.get(name)?.bytes ?? 0;
    held.delete(name);
  };

  const hold = async (entry: LocalEntry): Promise<void> => {
    const part: HeldPart = { method: entry.method, chunks: [], bytes: 0 };
    held.set(entry.name, part);
    for await (const chunk of entryChunks(entry)) {
      part.bytes += chunk.length;
      heldBytes += chunk.length;
      if (part.bytes > maxPartBytes) {
        throw limitExceeded(
          'maxPartBytes',
          maxPartBytes,
          `Part "${entry.name}" arrives before the parts it needs and holds at least ${part.bytes} compressed bytes`
        );
      }
      if (heldBytes > maxTotalBytes) {
        throw limitExceeded(
          'maxTotalBytes',
          maxTotalBytes,
          `Sheets that arrive before the parts they need hold at least ${heldBytes} compressed bytes`
        );
      }
      part.chunks.push(chunk);
    }
  };

  const contextOf = (path: string, date1904: boolean): SheetContext => ({
    path,
    sharedStrings: sharedStrings ?? [],
    dates: { dateStyles: dateStyles ?? new Set(), date1904 },
    styleOf: stylePart?.prepare(styles, themeXml),
    rowLayout: options?.rowLayout,
  });

  async function* heldRows(
    path: string,
    date1904: boolean
  ): AsyncGenerator<StreamedRow<StyledCell>> {
    const part = held.get(path) as HeldPart;
    held.clear();
    async function* replay(): AsyncGenerator<Uint8Array> {
      while (part.chunks.length > 0) yield part.chunks.shift() as Uint8Array;
    }
    yield* rowsOf(
      inflateChunks(path, part.method, replay()),
      contextOf(path, date1904),
      maxPartBytes
    );
  }

  try {
    for await (const entry of localEntries(chunkQueue(chunks))) {
      const { name } = entry;
      if (name === WORKBOOK_PATH) {
        workbook = await readWhole(entry);
        selectSheet(workbook, undefined, options?.sheet);
      } else if (name === RELATIONSHIPS_PATH) {
        relationships = await readWhole(entry);
      } else if (name === STYLES_PATH) {
        const tree = await readWhole(entry);
        dateStyles = dateStylesOf(tree);
        if (stylePart) styles = tree;
      } else if (name === THEME_PATH && stylePart) {
        themeXml = await readText(
          name,
          inflateChunks(name, entry.method, entryChunks(entry)),
          maxPartBytes
        );
      } else if (name === SHARED_STRINGS_PATH) {
        sharedStrings = await readSharedStrings(
          name,
          inflateChunks(name, entry.method, entryChunks(entry)),
          maxPartBytes
        );
      } else if (isCandidate(name)) {
        if (target && ready()) {
          yield* rowsOf(
            inflateChunks(name, entry.method, entryChunks(entry)),
            contextOf(target.path, target.date1904),
            maxPartBytes
          );
          return;
        }
        await hold(entry);
      }

      if (!target && workbook && relationships) {
        target = selectSheet(workbook, relationships, options?.sheet);
        for (const heldName of held.keys()) if (heldName !== target.path) release(heldName);
      }
      if (target && held.has(target.path) && ready()) {
        yield* heldRows(target.path, target.date1904);
        return;
      }
    }

    target ??= selectSheet(workbook, relationships, options?.sheet);
    if (!held.has(target.path)) {
      throw new ExcelBridgeError('INVALID_FILE', `Invalid Excel file: ${target.path} is missing`);
    }
    yield* heldRows(target.path, target.date1904);
  } catch (error) {
    throw wrapFailure(error);
  }
}

const isOneWay = (input: unknown): input is OneWayInput =>
  typeof input === 'object' &&
  input !== null &&
  (typeof (input as ReadableStream).getReader === 'function' ||
    typeof (input as AsyncIterable<Uint8Array>)[Symbol.asyncIterator] === 'function');

async function* bytesOf(input: OneWayInput): AsyncGenerator<Uint8Array> {
  const iterator: AsyncIterator<unknown> =
    typeof (input as ReadableStream).getReader === 'function'
      ? readerIterator((input as ReadableStream<Uint8Array>).getReader())
      : (input as AsyncIterable<Uint8Array>)[Symbol.asyncIterator]();
  try {
    for (let next = await iterator.next(); !next.done; next = await iterator.next()) {
      if (!(next.value instanceof Uint8Array)) {
        throw callerError('Expected the stream to yield Uint8Array chunks');
      }
      yield next.value;
    }
  } finally {
    await iterator.return?.();
  }
}

const readerIterator = (
  reader: ReadableStreamDefaultReader<Uint8Array>
): AsyncIterator<unknown> => ({
  next: () => reader.read() as Promise<IteratorResult<unknown>>,
  return: async () => {
    await reader.cancel().catch(() => undefined);
    return { done: true, value: undefined };
  },
});

export function streamSheetRows(
  input: StreamInput,
  options: StreamSheetRowsOptions & { styles: ReadStreamStylesPart }
): AsyncGenerator<StreamedRow<StyledCell>, void, undefined>;
export function streamSheetRows(
  input: StreamInput,
  options?: StreamSheetRowsOptions
): AsyncGenerator<StreamedRow, void, undefined>;
export async function* streamSheetRows(
  input: StreamInput,
  options?: StreamSheetRowsOptions
): AsyncGenerator<StreamedRow<StyledCell>, void, undefined> {
  if (isOneWay(input)) {
    const chunks = bytesOf(input);
    try {
      yield* streamRowsFromChunks(chunks, options);
    } finally {
      await chunks.return(undefined);
    }
  } else {
    yield* streamRowsFromSource(sourceOf(input), options);
  }
}
