import { invalidInput } from './errors';

export const RULE_OPERATORS: ReadonlySet<string> = new Set([
  'between',
  'notBetween',
  'equal',
  'notEqual',
  'greaterThan',
  'lessThan',
  'greaterThanOrEqual',
  'lessThanOrEqual',
]);

export const VALIDATION_TYPES: ReadonlySet<string> = new Set([
  'list',
  'whole',
  'decimal',
  'textLength',
  'date',
  'time',
  'custom',
]);

export const checkName = <T extends string>(
  names: ReadonlySet<string>,
  name: T,
  range: string
): T => {
  if (!names.has(name)) throw invalidInput(`Unknown rule type or operator "${name}" at ${range}`);
  return name;
};
