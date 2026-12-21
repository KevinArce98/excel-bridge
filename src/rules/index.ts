import { invalidInput } from '../core/errors';
import { StyleManager } from '../core/style-manager';
import {
  generateConditionalFormattingXml,
  generateDataValidationsXml,
} from '../core/xml-templates';
import type { SheetRulesPart } from '../core/parts';
import type { CellValidation, ConditionalFormat, FormatExtensionSheet } from '../core/types';

export type { SheetRulesPart } from '../core/parts';

export interface SheetRules {
  validations?: CellValidation[];
  conditionalFormats?: ConditionalFormat[];
}

export const sheetRules = ({
  validations = [],
  conditionalFormats = [],
}: SheetRules): SheetRulesPart => {
  const validationList = validations.map(validation => ({ ...validation }));
  const formatList = conditionalFormats.map(format => ({ ...format }));
  const validationsXml = generateDataValidationsXml(validationList);
  const checked: FormatExtensionSheet = { rules: '', counters: { counts: {} } };
  generateConditionalFormattingXml(formatList, new StyleManager(), checked);
  if (checked.rules) {
    throw invalidInput(
      'The streaming writer does not write the Excel 2010 options of dataBar() or iconSet(); use ExcelWriter'
    );
  }
  return {
    kind: 'sheetRules',
    validations: validationList,
    conditionalFormats: formatList,
    xml: styles =>
      generateConditionalFormattingXml(formatList, styles, {
        rules: '',
        counters: { counts: {} },
      }) + validationsXml,
  };
};
