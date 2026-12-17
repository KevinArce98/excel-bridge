import { CellValidation, DataValidationOperator } from '../core/types';
import { dateToExcelSerial } from '../core/date-utils';
import { invalidInput } from '../core/errors';

const MAX_INLINE_LIST_LENGTH = 255;

type RangeOperator = Exclude<DataValidationOperator, never>;

export const dataValidation = {
  list(range: string, values: string[]): CellValidation {
    const withComma = values.find(value => value.includes(','));
    if (withComma !== undefined) {
      throw invalidInput(
        `List option "${withComma}" contains a comma; put the options in cells and pass a range formula`
      );
    }
    const joined = values.join(',');
    if (joined.length > MAX_INLINE_LIST_LENGTH) {
      throw invalidInput(
        `List options take ${joined.length} characters, over Excel's limit of ${MAX_INLINE_LIST_LENGTH}; put them in cells and pass a range formula`
      );
    }
    return { range, type: 'list', formula1: `"${joined.replace(/"/g, '""')}"` };
  },

  wholeNumber(
    range: string,
    operator: RangeOperator,
    value: number,
    value2?: number
  ): CellValidation {
    return numericRule('whole', range, operator, value, value2);
  },

  decimal(range: string, operator: RangeOperator, value: number, value2?: number): CellValidation {
    return numericRule('decimal', range, operator, value, value2);
  },

  textLength(
    range: string,
    operator: RangeOperator,
    value: number,
    value2?: number
  ): CellValidation {
    return numericRule('textLength', range, operator, value, value2);
  },

  dateBetween(range: string, start: Date, end: Date): CellValidation {
    return {
      range,
      type: 'date',
      operator: 'between',
      formula1: String(dateToExcelSerial(start)),
      formula2: String(dateToExcelSerial(end)),
    };
  },
};

const numericRule = (
  type: CellValidation['type'],
  range: string,
  operator: RangeOperator,
  value: number,
  value2?: number
): CellValidation => ({
  range,
  type,
  operator,
  formula1: String(value),
  ...(value2 !== undefined ? { formula2: String(value2) } : {}),
});
