import { readThreadedComments } from '../reader/threaded-comments';
import { threadedComment } from '../threaded-comments';
import type { WorkbookThreadedCommentsPart } from './parts';

export const workbookThreadedComments = (): WorkbookThreadedCommentsPart => ({
  kind: 'workbookThreadedComments',
  reader: readThreadedComments(),
  threadedComment,
});
