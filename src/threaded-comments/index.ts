import { invalidInput } from '../core/errors';
import { formatRange, parseRange } from '../core/cell-ref';
import { escapeCellText, escapeXmlAttr } from '../core/xml-escape';
import { XML_NS } from '../core/constants';
import { EXCEL_LIMITS, isDate } from '../core/date-utils';
import { addWorkbookRelationship, nextNumber } from '../core/drawings';
import type { AttachmentPackage, SheetThreadedComment } from '../core/drawings';
import { commentsAttachment, notesOf } from '../notes';
import type { LegacyComment } from '../notes';
import type { ThreadedComment, ThreadedCommentOptions, ThreadedCommentReply } from '../core/types';

export type { SheetThreadedComment } from '../core/drawings';

export const THREADED_COMMENTS_NS =
  'http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments';
const OFFICE_2017_RELATIONSHIPS = 'http://schemas.microsoft.com/office/2017/10/relationships/';
const THREADED_CONTENT_TYPE = 'application/vnd.ms-excel.threadedcomments+xml';
const PERSON_CONTENT_TYPE = 'application/vnd.ms-excel.person+xml';
const PERSON_PATH = 'xl/persons/person.xml';
const LEGACY_NOTICE =
  '[Threaded comment]\n\nYour version of Excel allows you to read this threaded comment; however, any edits to it will get removed if the file is opened in a newer version of Excel. Learn more: https://go.microsoft.com/fwlink/?linkid=870924\n\nComment:\n    ';
const FNV_OFFSET = 0x811c9dc5;
const FNV_PRIME = 16777619;
const GUID_WORDS = 4;

const hashWord = (text: string): string => {
  let hash = FNV_OFFSET;
  for (let index = 0; index < text.length; index++) {
    hash = Math.imul(hash ^ text.charCodeAt(index), FNV_PRIME);
  }
  return (hash >>> 0).toString(16).padStart(8, '0');
};

export const stableGuid = (text: string): string => {
  const hex = Array.from({ length: GUID_WORDS }, (_, word) => hashWord(`${word}:${text}`))
    .join('')
    .toUpperCase();
  return `{${hex.slice(0, 8)}-${hex.slice(8, 12)}-4${hex.slice(13, 16)}-${'89AB'[parseInt(hex[16], 16) & 3]}${hex.slice(17, 20)}-${hex.slice(20)}}`;
};

export const personId = (author: string): string => stableGuid(`person:${author}`);

const positionOf = (cell: string) => parseRange(cell).start;

const inCellOrder = (entries: ReadonlyArray<Readonly<ThreadedComment>>) =>
  [...entries].sort((a, b) => {
    const first = positionOf(a.cell);
    const second = positionOf(b.cell);
    return first.row - second.row || first.col - second.col;
  });

const commentDate = (date: Date): string => date.toISOString().slice(0, 22);

const commentXml = (
  cell: string,
  comment: ThreadedCommentReply,
  id: string,
  parentId?: string,
  done?: boolean
): string =>
  `<threadedComment ref="${cell}" dT="${commentDate(comment.date ?? new Date())}" personId="${personId(comment.author)}" id="${id}"${parentId ? ` parentId="${parentId}"` : ''}${done ? ' done="1"' : ''}><text>${escapeCellText(comment.text)}</text></threadedComment>`;

const legacyText = (entry: ThreadedComment): string =>
  LEGACY_NOTICE +
  entry.text +
  (entry.replies ?? []).map(reply => `\nReply:\n    ${reply.text}`).join('');

const threadedCommentPackage: AttachmentPackage<SheetThreadedComment> = {
  prepare: (items, counters, sheet, workbook) => {
    const notes = sheet.notes ?? [];
    if (notes.some(item => !item?.notesPackage)) {
      throw invalidInput('Create each entry of notes with note()');
    }
    const legacy: LegacyComment[] = notesOf(notes);
    const taken = new Set(legacy.map(entry => entry.cell));
    const number = nextNumber(counters, 'threadedComments');
    const entries = inCellOrder(items.map(item => item.threadedComment));

    let threadsXml = '';
    for (const entry of entries) {
      if (taken.has(entry.cell)) {
        throw invalidInput(
          `Cell ${entry.cell} has two comments: a cell takes one note or one threaded comment`
        );
      }
      taken.add(entry.cell);
      const id = stableGuid(`threadedComment:${number}:${entry.cell}`);
      legacy.push({ cell: entry.cell, author: `tc=${id}`, uid: id, text: legacyText(entry) });
      threadsXml += commentXml(entry.cell, entry, id, undefined, entry.resolved);
      entry.replies?.forEach((reply, index) => {
        threadsXml += commentXml(
          entry.cell,
          reply,
          stableGuid(`threadedComment:${number}:${entry.cell}:${index}`),
          id
        );
      });
    }

    const comments = commentsAttachment(legacy, counters);
    const path = `xl/threadedComments/threadedComment${number}.xml`;
    const threadsPart = [
      path,
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<ThreadedComments xmlns="${THREADED_COMMENTS_NS}" xmlns:x="${XML_NS.spreadsheetml}">${threadsXml}</ThreadedComments>`,
    ] as const;
    const relationships = [
      ...comments.relationships,
      [
        `${OFFICE_2017_RELATIONSHIPS}threadedComment`,
        `../threadedComments/threadedComment${number}.xml`,
      ],
    ] as const;
    if (number > 1) {
      return {
        ...comments,
        parts: [...comments.parts, threadsPart],
        overrides: [...comments.overrides, [path, THREADED_CONTENT_TYPE]],
        relationships,
      };
    }

    const authors = new Set<string>();
    for (const each of workbook?.sheets ?? [sheet]) {
      const threads = (each.threadedComments ?? []).flatMap(item =>
        item?.threadedComment ? [item.threadedComment] : []
      );
      for (const entry of inCellOrder(threads)) {
        authors.add(entry.author);
        entry.replies?.forEach(reply => authors.add(reply.author));
      }
    }
    const personsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<personList xmlns="${THREADED_COMMENTS_NS}" xmlns:x="${XML_NS.spreadsheetml}">${[...authors]
      .map(
        author =>
          `<person displayName="${escapeXmlAttr(author)}" id="${personId(author)}" userId="${escapeXmlAttr(author)}" providerId="None"/>`
      )
      .join('')}</personList>`;

    return {
      ...comments,
      parts: [...comments.parts, threadsPart, [PERSON_PATH, personsXml]],
      overrides: [
        ...comments.overrides,
        [path, THREADED_CONTENT_TYPE],
        [PERSON_PATH, PERSON_CONTENT_TYPE],
      ],
      relationships,
      finish: files => {
        addWorkbookRelationship(files, `${OFFICE_2017_RELATIONSHIPS}person`, 'persons/person.xml');
      },
    };
  },
};

const toHundredths = (date: Date): Date => new Date(Math.floor(date.getTime() / 10) * 10);

const checkComment = (
  cell: string,
  label: string,
  comment: ThreadedCommentReply | undefined
): void => {
  if (typeof comment?.author !== 'string' || !comment.author.trim()) {
    throw invalidInput(`The ${label} on ${cell} needs an author`);
  }
  if (typeof comment.text !== 'string') throw invalidInput(`The ${label} on ${cell} needs text`);
  if (comment.text.length > EXCEL_LIMITS.MAX_CELL_LENGTH) {
    throw invalidInput(
      `The ${label} on ${cell} has ${comment.text.length} characters, over Excel's limit of ${EXCEL_LIMITS.MAX_CELL_LENGTH}`
    );
  }
  if (comment.date !== undefined && !isDate(comment.date)) {
    throw invalidInput(`The date of the ${label} on ${cell} must be a valid Date`);
  }
};

export const threadedComment = (
  cell: string,
  options: ThreadedCommentOptions
): SheetThreadedComment => {
  const range = parseRange(cell);
  if (range.start.row !== range.end.row || range.start.col !== range.end.col) {
    throw invalidInput(`A threaded comment goes on one cell, not the range ${cell}`);
  }
  const ref = formatRange(range);
  checkComment(ref, 'threaded comment', options);
  const { author, text, date, replies = [], resolved } = options;
  if (!Array.isArray(replies)) {
    throw invalidInput(`replies of the threaded comment on ${ref} must be an array`);
  }
  if (resolved !== undefined && typeof resolved !== 'boolean') {
    throw invalidInput(`resolved on the threaded comment on ${ref} must be true or false`);
  }
  replies.forEach(reply => checkComment(ref, 'reply', reply));
  const created = toHundredths(date ?? new Date());
  const entry: ThreadedComment = {
    cell: ref,
    author,
    text,
    date: created,
    ...(replies.length > 0
      ? {
          replies: replies.map(reply => ({
            author: reply.author,
            text: reply.text,
            date: toHundredths(reply.date ?? created),
          })),
        }
      : {}),
    ...(resolved ? { resolved } : {}),
  };
  return { threadedComment: entry, threadedCommentPackage };
};
