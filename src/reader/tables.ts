import { relationshipIdOf } from '../core/package-paths';
import {
  DEFAULT_TABLE_STYLE,
  TABLE_STYLE_FLAGS,
  TOTALS_ROW_FUNCTION,
  isTableStyle,
} from '../core/rule-names';
import type { TableDefinition, TableStyle, TotalsRowFunction } from '../core/types';
import { decodeEscapes, toArray } from './cells';
import { isFlag, isOff, parseOptionalPart } from './sheet-parts';
import type { SheetPartReader, SheetRelationship } from './sheet-parts';
import type { XmlTree } from './xml';

export type ReadTablesPart = SheetPartReader<'readTables', TableDefinition>;

const readSheetTables = (
  worksheet: XmlTree | undefined,
  relationships: SheetRelationship[],
  files: Record<string, string>
): TableDefinition[] =>
  toArray(worksheet?.tableParts?.tablePart).flatMap((part: unknown) => {
    const id = relationshipIdOf(part);
    const relationship = relationships.find(entry => entry.kind === 'table' && entry.id === id);
    const tree = parseOptionalPart(relationship && files[relationship.target])?.table;
    const name = tree?.displayName ?? tree?.name;
    if (!tree?.ref || !name || isOff(tree.headerRowCount)) return [];
    const definition: TableDefinition = { range: String(tree.ref), name: String(name) };
    const info = tree.tableStyleInfo;
    if (isTableStyle(info?.name) && info.name !== DEFAULT_TABLE_STYLE) {
      definition.style = info.name as TableStyle;
    }
    if (info && typeof info === 'object') {
      for (const flag of TABLE_STYLE_FLAGS) {
        const on = isFlag(info[flag]);
        if (on !== (flag === 'showRowStripes')) definition[flag] = on;
      }
    }
    if (Number(tree.totalsRowCount) > 0) {
      const totals: NonNullable<TableDefinition['totalsRow']> = {};
      for (const column of toArray(tree.tableColumns?.tableColumn)) {
        const header = decodeEscapes(String(column?.name ?? ''));
        if (TOTALS_ROW_FUNCTION.test(column?.totalsRowFunction)) {
          totals[header] = column.totalsRowFunction as TotalsRowFunction;
        } else if (column?.totalsRowLabel !== undefined) {
          totals[header] = { label: decodeEscapes(String(column.totalsRowLabel)) };
        }
      }
      definition.totalsRow = totals;
    }
    return [definition];
  });

export const readTables = (): ReadTablesPart => ({
  kind: 'readTables',
  relationships: ['table'],
  read: readSheetTables,
});
