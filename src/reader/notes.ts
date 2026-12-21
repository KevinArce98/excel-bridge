import { MAX_NOTE_PIXELS, NOTE_SIZE } from '../core/drawings';
import { relationshipIdOf } from '../core/package-paths';
import type { Note } from '../core/types';
import { columnIndexToLetter, extractStringItem, extractText, toArray } from './cells';
import { parseOptionalPart } from './sheet-parts';
import type { SheetPartReader, SheetRelationship } from './sheet-parts';
import type { XmlTree } from './xml';

export type ReadNotesPart = SheetPartReader<'readNotes', Note>;

const NOTE_ANCHOR = /ObjectType=["']Note["']/;

const noteShapes = (vml?: string): Map<string, Partial<Note>> => {
  const shapes = new Map<string, Partial<Note>>();
  for (const shape of vml?.split(/<v:shape\b/).slice(1) ?? []) {
    const row = /<x:Row>\s*(\d+)/.exec(shape)?.[1];
    const column = /<x:Column>\s*(\d+)/.exec(shape)?.[1];
    if (!NOTE_ANCHOR.test(shape) || row === undefined || column === undefined) continue;
    const details: Partial<Note> = {};
    for (const side of ['width', 'height'] as const) {
      const points = Number(new RegExp(`[;"'\\s]${side}:\\s*([\\d.]+)pt`).exec(shape)?.[1]);
      const pixels = Math.round(points / 0.75);
      if (pixels >= 1 && pixels <= MAX_NOTE_PIXELS && pixels !== NOTE_SIZE[side]) {
        details[side] = pixels;
      }
    }
    if (/<x:Visible\b/.test(shape)) details.visible = true;
    shapes.set(`${columnIndexToLetter(Number(column))}${Number(row) + 1}`, details);
  }
  return shapes;
};

const readSheetNotes = (
  worksheet: XmlTree | undefined,
  relationships: SheetRelationship[],
  files: Record<string, string>
): Note[] => {
  const comments = relationships.find(relationship => relationship.kind === 'comments');
  const tree = parseOptionalPart(comments && files[comments.target])?.comments;
  if (!tree) return [];
  const authors = toArray(tree.authors?.author).map(author => extractText(author));
  const legacyId = relationshipIdOf(worksheet?.legacyDrawing);
  const vml = relationships.find(
    relationship => relationship.kind === 'vmlDrawing' && relationship.id === legacyId
  );
  const shapes = noteShapes(vml && files[vml.target]);
  const threaded = relationships.some(relationship => relationship.kind === 'threadedComment');
  return toArray(tree.commentList?.comment).flatMap((comment: XmlTree) => {
    const author = authors[Number(comment?.authorId)];
    if (comment?.ref === undefined || (threaded && author?.startsWith('tc='))) return [];
    const cell = String(comment.ref).toUpperCase();
    return [
      {
        cell,
        text: extractStringItem(comment.text),
        ...(author ? { author } : {}),
        ...shapes.get(cell),
      },
    ];
  });
};

export const readNotes = (): ReadNotesPart => ({
  kind: 'readNotes',
  relationships: ['comments', 'vmlDrawing'],
  read: readSheetNotes,
});
