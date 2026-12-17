import { isDateNumFmtId } from '../core/date-utils';
import { ExcelBridgeError, invalidInput } from '../core/errors';
import { relationshipIdOf, resolvePartPath } from '../core/package-paths';
import { padRow, parseCell, extractStringItem, rowIndexOf, toArray } from './cells';
import type { DateContext, SharedFormulaMaster } from './cells';
import { scanElements } from './element-scanner';
import { parseXml } from './xml';
import type { XmlTree } from './xml';
import { decodeText, inflateEntry, readEntryText, readZipDirectory, sourceOf } from './zip-source';
import type { ByteSource, ZipEntry } from './zip-source';
import type { ParsedRow } from './index';

export interface StreamSheetRowsOptions {
  sheet?: string | number;
  maxPartBytes?: number;
}

export interface StreamedRow {
  index: number;
  cells: ParsedRow;
}

const DEFAULT_MAX_PART_BYTES = 268_435_456;

interface SheetTarget {
  entry: ZipEntry;
  sharedStrings?: ZipEntry;
  dates: DateContext;
}

const resolveMaxPartBytes = (options?: StreamSheetRowsOptions): number => {
  const value = options?.maxPartBytes;
  if (value === undefined) return DEFAULT_MAX_PART_BYTES;
  if (!(typeof value === 'number' && value > 0)) {
    throw invalidInput('maxPartBytes must be a number above 0, or Infinity');
  }
  return value;
};

const checkSheetOption = (sheet: unknown): void => {
  if (sheet === undefined || typeof sheet === 'string') return;
  if (!(typeof sheet === 'number' && Number.isInteger(sheet) && sheet >= 0)) {
    throw invalidInput('sheet must be a sheet name or an index of 0 or more');
  }
};

const failureCode = (error: unknown) =>
  error instanceof ExcelBridgeError && error.code !== 'INVALID_INPUT' ? error.code : 'INVALID_FILE';

const wrapFailure = (error: unknown): ExcelBridgeError =>
  new ExcelBridgeError(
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

const readPart = async (
  source: ByteSource,
  entries: Map<string, ZipEntry>,
  name: string,
  maxPartBytes: number
): Promise<XmlTree | undefined> => {
  const entry = entries.get(name);
  return entry ? parsePart(name, await readEntryText(source, entry, maxPartBytes)) : undefined;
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

const sheetPathOf = (sheet: XmlTree, relationships: XmlTree | undefined, index: number): string => {
  const id = relationshipIdOf(sheet);
  const target = toArray(relationships?.Relationships?.Relationship).find(
    (relationship: XmlTree) => relationship?.Id !== undefined && String(relationship.Id) === id
  )?.Target;
  return target !== undefined
    ? resolvePartPath('xl', String(target))
    : `xl/worksheets/sheet${sheet.sheetId ?? index + 1}.xml`;
};

const openSheet = async (
  source: ByteSource,
  wanted: string | number | undefined,
  maxPartBytes: number
): Promise<SheetTarget> => {
  let selectionError: ExcelBridgeError | undefined;
  try {
    const entries = await readZipDirectory(source);
    const workbook = await readPart(source, entries, 'xl/workbook.xml', maxPartBytes);
    if (!workbook?.workbook)
      throw new ExcelBridgeError('INVALID_FILE', 'Invalid Excel file structure');

    const sheets = toArray(workbook.workbook.sheets?.sheet) as XmlTree[];
    const names = sheets.map((sheet, index) => String(sheet?.name ?? `Sheet${index + 1}`));
    const position = typeof wanted === 'string' ? names.indexOf(wanted) : (wanted ?? 0);
    if (position < 0 || position >= sheets.length) {
      const asked = typeof wanted === 'string' ? `"${wanted}"` : String(wanted);
      selectionError = invalidInput(
        `Sheet ${asked} is not in the workbook. Sheets: ${names.map(name => `"${name}"`).join(', ')}`
      );
      throw selectionError;
    }

    const relationships = await readPart(
      source,
      entries,
      'xl/_rels/workbook.xml.rels',
      maxPartBytes
    );
    const path = sheetPathOf(sheets[position], relationships, position);
    const entry = entries.get(path);
    if (!entry)
      throw new ExcelBridgeError('INVALID_FILE', `Invalid Excel file: ${path} is missing`);

    const styles = await readPart(source, entries, 'xl/styles.xml', maxPartBytes);
    const workbookProperties = workbook.workbook.workbookPr;
    const date1904 =
      workbookProperties?.date1904 === '1' || workbookProperties?.date1904 === 'true';

    return {
      entry,
      sharedStrings: entries.get('xl/sharedStrings.xml'),
      dates: { dateStyles: dateStylesOf(styles), date1904 },
    };
  } catch (error) {
    if (error === selectionError) throw error;
    throw wrapFailure(error);
  }
};

const elementsOf = (
  source: ByteSource,
  entry: ZipEntry,
  localName: string,
  containerName: string,
  maxPartBytes: number
): AsyncGenerator<string> =>
  scanElements(decodeText(inflateEntry(source, entry)), localName, containerName, maxPartBytes);

const readSharedStrings = async (
  source: ByteSource,
  entry: ZipEntry | undefined,
  maxPartBytes: number
): Promise<string[]> => {
  const strings: string[] = [];
  if (!entry) return strings;
  for await (const element of elementsOf(source, entry, 'si', 'sst', maxPartBytes)) {
    strings.push(extractStringItem(parsePart(entry.name, element).si));
  }
  return strings;
};

export async function* streamRowsFromSource(
  source: ByteSource,
  options?: StreamSheetRowsOptions
): AsyncGenerator<StreamedRow, void, undefined> {
  const maxPartBytes = resolveMaxPartBytes(options);
  checkSheetOption(options?.sheet);
  const target = await openSheet(source, options?.sheet, maxPartBytes);

  try {
    const sharedStrings = await readSharedStrings(source, target.sharedStrings, maxPartBytes);
    const sharedFormulas = new Map<string, SharedFormulaMaster>();
    let previousRow = -1;

    for await (const element of elementsOf(
      source,
      target.entry,
      'row',
      'sheetData',
      maxPartBytes
    )) {
      const row = parsePart(target.entry.name, element).row;
      const index = rowIndexOf(row, previousRow);
      previousRow = index;

      const cells: ParsedRow = [];
      let previousColumn = -1;
      for (const cell of toArray(row?.c)) {
        const parsed = parseCell(
          cell,
          index,
          previousColumn,
          sharedStrings,
          target.dates,
          sharedFormulas
        );
        previousColumn = parsed.columnIndex;
        cells[previousColumn] = parsed;
      }
      if (cells.length === 0) continue;
      padRow(cells, index);
      yield { index, cells };
    }
  } catch (error) {
    throw wrapFailure(error);
  }
}

export async function* streamSheetRows(
  input: Uint8Array | ArrayBuffer | Blob,
  options?: StreamSheetRowsOptions
): AsyncGenerator<StreamedRow, void, undefined> {
  yield* streamRowsFromSource(sourceOf(input), options);
}
