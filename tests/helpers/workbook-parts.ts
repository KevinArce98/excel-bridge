import {
  workbookCharts,
  workbookFormatExtensions,
  workbookPivotTables,
  workbookThreadedComments,
  workbookUnknownParts,
} from '../../src';
import type { WorkbookParts } from '../../src';

export const ALL_PARTS: WorkbookParts = {
  charts: workbookCharts(),
  pivotTables: workbookPivotTables(),
  threadedComments: workbookThreadedComments(),
  formatExtensions: workbookFormatExtensions(),
  unknownParts: workbookUnknownParts(),
};

export const MODEL_PARTS: WorkbookParts = { ...ALL_PARTS, unknownParts: undefined };
