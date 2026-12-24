import { resolvePartPath } from '../core/package-paths';
import { toArray } from './cells';
import { parseXml } from './xml';
import type { XmlTree } from './xml';

export const isFlag = (value: unknown): boolean => value === '1' || value === 'true';

export const isOff = (value: unknown): boolean => value === '0' || value === 'false';

export const parseOptionalPart = (xml?: string): XmlTree | undefined => {
  if (!xml) return undefined;
  try {
    return parseXml(xml);
  } catch {
    return undefined;
  }
};

const RELATIONSHIP_KINDS = [
  'comments',
  'vmlDrawing',
  'table',
  'threadedComment',
  'pivotTable',
] as const;

export type SheetRelationshipKind = (typeof RELATIONSHIP_KINDS)[number];

export interface SheetRelationship {
  id: string;
  kind: SheetRelationshipKind;
  target: string;
}

export const sheetRelationshipsOf = (sheetPath: string, relsXml?: string): SheetRelationship[] => {
  const directory = sheetPath.slice(0, sheetPath.lastIndexOf('/'));
  return toArray(parseOptionalPart(relsXml)?.Relationships?.Relationship).flatMap(
    (relationship: XmlTree) => {
      const kind = RELATIONSHIP_KINDS.find(name => String(relationship?.Type).endsWith(`/${name}`));
      return kind && relationship.Id && relationship.Target
        ? [
            {
              id: String(relationship.Id),
              kind,
              target: resolvePartPath(directory, String(relationship.Target)),
            },
          ]
        : [];
    }
  );
};

export interface SheetPartReader<Kind extends string, Value> {
  readonly kind: Kind;
  readonly relationships: readonly SheetRelationshipKind[];
  readonly read: (
    worksheet: XmlTree | undefined,
    relationships: SheetRelationship[],
    files: Record<string, string>,
    load: (paths: string[]) => void
  ) => Value[];
}
