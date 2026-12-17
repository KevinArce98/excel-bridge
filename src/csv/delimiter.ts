import { invalidInput } from '../core/errors';

export const checkedDelimiter = (delimiter: string): string => {
  if (delimiter.length !== 1 || /["\r\n]/.test(delimiter)) {
    throw invalidInput(
      `CSV delimiter must be one character other than a quote or a line break, got ${JSON.stringify(delimiter)}`
    );
  }
  return delimiter;
};
