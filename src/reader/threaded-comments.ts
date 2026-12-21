import { resolvePartPath } from '../core/package-paths';
import { isDate } from '../core/date-utils';
import type { ThreadedComment } from '../core/types';
import { decodeEscapes, extractText, toArray } from './cells';
import { isFlag, parseOptionalPart } from './sheet-parts';
import type { SheetPartReader, SheetRelationship } from './sheet-parts';
import type { XmlTree } from './xml';

export type ReadThreadedCommentsPart = SheetPartReader<'readThreadedComments', ThreadedComment>;

const COMMENT_DATE =
  /^(\d{4}-\d{2}-\d{2}T\d{2}:\d{2})(?::(\d{2}))?(?:\.(\d+))?(Z|[+-]\d{2}:\d{2})?$/;

const parseCommentDate = (value: unknown): Date | undefined => {
  const match = COMMENT_DATE.exec(String(value));
  if (!match) return undefined;
  const [, minutes, seconds = '00', fraction = '', zone = 'Z'] = match;
  const date = new Date(`${minutes}:${seconds}.${fraction.slice(0, 3).padEnd(3, '0')}${zone}`);
  return isDate(date) ? date : undefined;
};

const personNames = (
  files: Record<string, string>,
  load: (paths: string[]) => void
): Map<string, string> => {
  const relationship = toArray(
    parseOptionalPart(files['xl/_rels/workbook.xml.rels'])?.Relationships?.Relationship
  ).find((entry: XmlTree) => String(entry?.Type).endsWith('/person') && entry.Target);
  const names = new Map<string, string>();
  if (!relationship) return names;
  const path = resolvePartPath('xl', String(relationship.Target));
  load([path]);
  for (const person of toArray(parseOptionalPart(files[path])?.personList?.person)) {
    if (person?.id !== undefined) names.set(String(person.id), String(person.displayName ?? ''));
  }
  return names;
};

const readSheetThreadedComments = (
  _worksheet: XmlTree | undefined,
  relationships: SheetRelationship[],
  files: Record<string, string>,
  load: (paths: string[]) => void
): ThreadedComment[] => {
  const parts = relationships.filter(relationship => relationship.kind === 'threadedComment');
  if (parts.length === 0) return [];
  const names = personNames(files, load);
  const threads: ThreadedComment[] = [];
  const byId = new Map<string, ThreadedComment>();
  for (const part of parts) {
    const tree = parseOptionalPart(files[part.target])?.ThreadedComments;
    for (const comment of toArray(tree?.threadedComment) as XmlTree[]) {
      if (comment?.ref === undefined) continue;
      const date = parseCommentDate(comment.dT);
      const entry = {
        author: names.get(String(comment.personId)) ?? '',
        text: decodeEscapes(extractText(comment.text)),
        ...(date ? { date } : {}),
      };
      if (comment.parentId !== undefined) {
        const parent = byId.get(String(comment.parentId));
        if (parent) (parent.replies ??= []).push(entry);
        continue;
      }
      const thread: ThreadedComment = {
        cell: String(comment.ref).toUpperCase(),
        ...entry,
        ...(isFlag(comment.done) ? { resolved: true } : {}),
      };
      byId.set(String(comment.id), thread);
      threads.push(thread);
    }
  }
  return threads;
};

export const readThreadedComments = (): ReadThreadedCommentsPart => ({
  kind: 'readThreadedComments',
  relationships: ['threadedComment'],
  read: readSheetThreadedComments,
});
