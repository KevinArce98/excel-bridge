import { dataBar, iconSet } from '../conditional';
import type { ConditionalFormat } from '../core/types';
import { modeledExtensionRules, readFormatExtensions } from '../reader/format-extensions';
import type { WorkbookFormatExtensionsPart } from './parts';

const writableFormat = (format: ConditionalFormat): ConditionalFormat =>
  format.type === 'dataBar'
    ? dataBar(format.range, format)
    : format.type === 'iconSet'
      ? iconSet(format.range, format)
      : format;

export const workbookFormatExtensions = (): WorkbookFormatExtensionsPart => ({
  kind: 'workbookFormatExtensions',
  reader: readFormatExtensions(),
  writable: writableFormat,
  modeledRules: modeledExtensionRules,
});
