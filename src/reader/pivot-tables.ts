import { formatRange, parseRange, quoteSheetName } from '../core/cell-ref';
import { relationshipsPathFor, resolvePartPath } from '../core/package-paths';
import { BUILT_IN_NUMBER_FORMATS } from '../core/number-formats';
import { DEFAULT_PIVOT_STYLE, PIVOT_SUMMARIZE_LABELS, isPivotStyle } from '../core/rule-names';
import type {
  PivotSummarize,
  PivotTableDefinition,
  PivotTableStyle,
  PivotValueField,
} from '../core/types';
import { decodeEscapes, toArray } from './cells';
import { isOff, parseOptionalPart } from './sheet-parts';
import type { SheetPartReader, SheetRelationship } from './sheet-parts';
import type { XmlTree } from './xml';

export interface ParsedPivotTable extends PivotTableDefinition {
  range: string;
}

export type ReadPivotTablesPart = SheetPartReader<'readPivotTables', ParsedPivotTable>;

const directoryOf = (path: string): string => path.slice(0, path.lastIndexOf('/'));

const cachePathOf = (pivotPath: string, files: Record<string, string>): string | undefined => {
  const relationship = toArray(
    parseOptionalPart(files[relationshipsPathFor(pivotPath)])?.Relationships?.Relationship
  ).find((entry: XmlTree) => String(entry?.Type).endsWith('/pivotCacheDefinition') && entry.Target);
  return relationship && resolvePartPath(directoryOf(pivotPath), String(relationship.Target));
};

const numberFormats = (files: Record<string, string>): Record<number, string> => {
  const formats: Record<number, string> = { ...BUILT_IN_NUMBER_FORMATS };
  for (const format of toArray(
    parseOptionalPart(files['xl/styles.xml'])?.styleSheet?.numFmts?.numFmt
  )) {
    if (format?.numFmtId !== undefined && format.formatCode !== undefined) {
      formats[Number(format.numFmtId)] = String(format.formatCode);
    }
  }
  return formats;
};

const sourceOf = (cache: XmlTree | undefined): string | undefined => {
  const source = cache?.cacheSource;
  const worksheet = source?.worksheetSource;
  if (!worksheet || (source.type !== undefined && source.type !== 'worksheet')) return undefined;
  if (worksheet.sheet !== undefined && worksheet.ref !== undefined) {
    return `${quoteSheetName(decodeEscapes(String(worksheet.sheet)))}!${String(worksheet.ref)}`;
  }
  return worksheet.name === undefined ? undefined : decodeEscapes(String(worksheet.name));
};

const readPivotTable = (
  tree: XmlTree | undefined,
  cache: XmlTree | undefined,
  formats: Record<number, string>
): ParsedPivotTable | undefined => {
  const source = sourceOf(cache);
  if (!tree?.name || !tree.location?.ref || !source) return undefined;
  const fieldNames = toArray(cache?.cacheFields?.cacheField).map((field: XmlTree) =>
    decodeEscapes(String(field?.name ?? ''))
  );
  const fieldsOf = (list: XmlTree | XmlTree[] | undefined, attribute: string): string[] =>
    toArray(list)
      .map((field: XmlTree) => Number(field?.[attribute]))
      .filter(index => index !== -2)
      .map(index => fieldNames[index]);
  const rows = fieldsOf(tree.rowFields?.field, 'x');
  const columns = fieldsOf(tree.colFields?.field, 'x');
  const filters = fieldsOf(tree.pageFields?.pageField, 'fld');
  const values = toArray(tree.dataFields?.dataField).map((field: XmlTree) => {
    const name = fieldNames[Number(field?.fld)];
    const summarize = (
      Object.hasOwn(PIVOT_SUMMARIZE_LABELS, field?.subtotal) ? field.subtotal : 'sum'
    ) as PivotSummarize;
    const numberFormat = Number(field?.numFmtId) ? formats[Number(field.numFmtId)] : undefined;
    const value: PivotValueField & { summarize: PivotSummarize; name: string } = {
      field: name,
      summarize,
      name:
        field?.name === undefined
          ? `${PIVOT_SUMMARIZE_LABELS[summarize]} of ${name}`
          : decodeEscapes(String(field.name)),
    };
    if (numberFormat !== undefined) value.numberFormat = numberFormat;
    return value;
  });
  const used = [...rows, ...columns, ...filters, ...values.map(value => value.field)];
  if (used.some(name => name === undefined)) return undefined;
  let location;
  try {
    location = parseRange(String(tree.location.ref));
  } catch {
    return undefined;
  }
  const top = filters.length
    ? Math.max(0, location.start.row - filters.length - 1)
    : location.start.row;
  const target = { row: top, col: location.start.col };
  const style = tree.pivotTableStyleInfo?.name;
  return {
    name: decodeEscapes(String(tree.name)),
    source,
    target: formatRange({ start: target, end: target }),
    rows,
    columns,
    values,
    filters,
    ...(isPivotStyle(style) && style !== DEFAULT_PIVOT_STYLE
      ? { style: style as PivotTableStyle }
      : {}),
    ...(isOff(tree.rowGrandTotals) && isOff(tree.colGrandTotals) ? { showGrandTotals: false } : {}),
    range: formatRange({ start: target, end: location.end }),
  };
};

const readSheetPivotTables = (
  _worksheet: XmlTree | undefined,
  relationships: SheetRelationship[],
  files: Record<string, string>,
  load: (paths: string[]) => void
): ParsedPivotTable[] => {
  const parts = relationships.filter(relationship => relationship.kind === 'pivotTable');
  if (parts.length === 0) return [];
  load(parts.map(part => relationshipsPathFor(part.target)));
  const caches = parts.map(part => cachePathOf(part.target, files));
  load(caches.filter((path): path is string => path !== undefined));
  const formats = numberFormats(files);
  return parts.flatMap((part, index) => {
    const cachePath = caches[index];
    const pivot = readPivotTable(
      parseOptionalPart(files[part.target])?.pivotTableDefinition,
      parseOptionalPart(cachePath && files[cachePath])?.pivotCacheDefinition,
      formats
    );
    return pivot ? [pivot] : [];
  });
};

export const readPivotTables = (): ReadPivotTablesPart => ({
  kind: 'readPivotTables',
  relationships: ['pivotTable'],
  read: readSheetPivotTables,
});
