import { excelSerialToDate, isDate, parseIsoDate } from '../core/date-utils';
import { ExcelBridgeError } from '../core/errors';
import type { ParsedSheet } from '../reader';
import { sheetToObjects } from './read';
import type { ObjectCellValue } from './read';

export interface StandardSchemaIssue {
  readonly message: string;
  readonly path?: ReadonlyArray<PropertyKey | { readonly key: PropertyKey }> | undefined;
}

export type StandardSchemaResult<Output> =
  | { readonly value: Output; readonly issues?: undefined }
  | { readonly issues: ReadonlyArray<StandardSchemaIssue> };

export interface StandardSchemaV1<Input = unknown, Output = Input> {
  readonly '~standard': {
    readonly version: 1;
    readonly vendor: string;
    readonly validate: (
      value: unknown
    ) => StandardSchemaResult<Output> | Promise<StandardSchemaResult<Output>>;
    readonly types?: { readonly input: Input; readonly output: Output } | undefined;
  };
}

export type SchemaFieldType = 'string' | 'number' | 'integer' | 'boolean' | 'date';

interface SchemaFieldTypes {
  string: string;
  number: number;
  integer: number;
  boolean: boolean;
  date: Date;
}

export type SchemaField = {
  [Type in SchemaFieldType]: {
    column: string;
    type: Type;
    required?: boolean;
    oneOf?: readonly SchemaFieldTypes[Type][];
    parse?: (value: ObjectCellValue) => unknown;
    validate?: ((value: SchemaFieldTypes[Type]) => string | undefined) | StandardSchemaV1;
  };
}[SchemaFieldType];

export type ImportSchema = Record<string, SchemaField>;

type FieldOutput<Field> = Field extends { validate: StandardSchemaV1<unknown, infer Output> }
  ? Output
  : Field extends { oneOf: readonly (infer Option)[] }
    ? Option
    : Field extends { type: infer Type extends SchemaFieldType }
      ? SchemaFieldTypes[Type]
      : never;

type RequiredKeys<Schema> = {
  [Key in keyof Schema]: Schema[Key] extends { required: true } ? Key : never;
}[keyof Schema];

type Flatten<Shape> = { [Key in keyof Shape]: Shape[Key] } & {};

export type InferSchemaRow<Schema extends ImportSchema> = Flatten<
  { [Key in RequiredKeys<Schema>]: FieldOutput<Schema[Key]> } & {
    [Key in Exclude<keyof Schema, RequiredKeys<Schema>>]?: FieldOutput<Schema[Key]>;
  }
>;

export type SchemaRowErrorReason = 'required' | 'type' | 'oneOf' | 'invalid' | 'missingColumn';

export interface SchemaRowError {
  row: number;
  column: string;
  value: unknown;
  reason: SchemaRowErrorReason;
  message: string;
}

export interface ReadSheetWithSchemaOptions<Output> {
  headerRow?: number;
  rowSchema?: StandardSchemaV1<unknown, Output>;
}

export interface SchemaReadResult<Row> {
  rows: Row[];
  errors: SchemaRowError[];
}

interface LocatedValue {
  value: ObjectCellValue;
  row: number;
}

type FieldCheck = { value: unknown } | { reason: SchemaRowErrorReason; detail: string };

const EXPECTED: Record<SchemaFieldType, string> = {
  string: 'text',
  number: 'a number',
  integer: 'a whole number',
  boolean: 'TRUE or FALSE',
  date: 'a date',
};

const NUMBER_TEXT = /^[-+]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][-+]?\d+)?$/;

const isBlank = (value: unknown): boolean =>
  value === null || value === undefined || (typeof value === 'string' && value.trim() === '');

const describeValue = (value: unknown): string => {
  if (isDate(value)) return value.toISOString();
  if (typeof value === 'object' && value !== null && 'error' in value) {
    return String((value as { error: unknown }).error);
  }
  return typeof value === 'string' ? JSON.stringify(value) : String(value);
};

const toNumber = (value: unknown): number | undefined => {
  if (typeof value === 'number') return value;
  if (typeof value === 'string' && NUMBER_TEXT.test(value.trim())) return Number(value.trim());
  return undefined;
};

const toBoolean = (value: unknown): boolean | undefined => {
  if (typeof value === 'boolean') return value;
  const text = String(value).trim().toLowerCase();
  if (typeof value === 'number' || typeof value === 'string') {
    if (text === 'true' || text === '1') return true;
    if (text === 'false' || text === '0') return false;
  }
  return undefined;
};

const toDate = (value: unknown): Date | undefined => {
  if (isDate(value)) return value;
  if (typeof value === 'number' && Number.isFinite(value)) return excelSerialToDate(value);
  return typeof value === 'string' ? parseIsoDate(value.trim()) : undefined;
};

const coerce = (type: SchemaFieldType, value: unknown): unknown => {
  switch (type) {
    case 'string':
      return typeof value === 'string'
        ? value
        : typeof value === 'number' || typeof value === 'boolean'
          ? String(value)
          : undefined;
    case 'number':
      return toNumber(value);
    case 'integer': {
      const number = toNumber(value);
      return number !== undefined && Number.isInteger(number) ? number : undefined;
    }
    case 'boolean':
      return toBoolean(value);
    case 'date':
      return toDate(value);
  }
};

const sameOption = (option: unknown, value: unknown): boolean =>
  Object.is(option, value) ||
  (isDate(option) && isDate(value) && option.getTime() === value.getTime());

const isStandardSchema = (candidate: unknown): candidate is StandardSchemaV1 =>
  (typeof candidate === 'object' || typeof candidate === 'function') &&
  candidate !== null &&
  '~standard' in candidate;

const runStandardSchema = <Output>(
  schema: StandardSchemaV1<unknown, Output>,
  value: unknown
): StandardSchemaResult<Output> => {
  const result = schema['~standard'].validate(value);
  if (typeof (result as { then?: unknown }).then === 'function') {
    throw new ExcelBridgeError(
      'UNSUPPORTED',
      `readSheetWithSchema runs synchronously, but the ${schema['~standard'].vendor} schema validated asynchronously`
    );
  }
  return result as StandardSchemaResult<Output>;
};

const issuesText = (issues: ReadonlyArray<StandardSchemaIssue>): string =>
  issues.map(issue => issue.message).join('; ') || 'is not valid';

const checkField = (field: SchemaField, raw: ObjectCellValue): FieldCheck => {
  let value: unknown = raw;
  if (field.parse) {
    try {
      value = field.parse(raw);
    } catch (error) {
      return { reason: 'invalid', detail: error instanceof Error ? error.message : String(error) };
    }
  }
  if (isBlank(value)) {
    return field.required ? { reason: 'required', detail: 'is required' } : { value: undefined };
  }

  const typed = coerce(field.type, value);
  if (typed === undefined) {
    return {
      reason: 'type',
      detail: `expected ${EXPECTED[field.type]}, got ${describeValue(value)}`,
    };
  }
  if (field.oneOf && !field.oneOf.some(option => sameOption(option, typed))) {
    return {
      reason: 'oneOf',
      detail: `${describeValue(typed)} is not one of ${field.oneOf.map(describeValue).join(', ')}`,
    };
  }

  const { validate } = field;
  if (isStandardSchema(validate)) {
    const result = runStandardSchema(validate, typed);
    return result.issues
      ? { reason: 'invalid', detail: issuesText(result.issues) }
      : { value: result.value };
  }
  const problem = validate
    ? (validate as (value: unknown) => string | undefined)(typed)
    : undefined;
  return problem === undefined ? { value: typed } : { reason: 'invalid', detail: problem };
};

const rowError = (
  row: number,
  column: string,
  value: unknown,
  reason: SchemaRowErrorReason,
  detail: string
): SchemaRowError => ({
  row,
  column,
  value,
  reason,
  message: `Row ${row}, column "${column}": ${detail}`,
});

const headerTexts = (sheet: Pick<ParsedSheet, 'data'>, headerRow: number): string[] =>
  (sheet.data.find(row => row?.find(cell => cell)?.rowIndex === headerRow) ?? []).map(cell =>
    cell && cell.type !== 'empty' ? String(cell.value).trim() : ''
  );

const issueKey = (issue: StandardSchemaIssue): PropertyKey | undefined => {
  const first = issue.path?.[0];
  return typeof first === 'object' && first !== null ? first.key : first;
};

export function readSheetWithSchema<
  const Schema extends ImportSchema,
  Output = InferSchemaRow<Schema>,
>(
  sheet: Pick<ParsedSheet, 'data'>,
  schema: Schema,
  { headerRow = 0, rowSchema }: ReadSheetWithSchemaOptions<Output> = {}
): SchemaReadResult<Output> {
  const headers = headerTexts(sheet, headerRow);
  const errors: SchemaRowError[] = [];
  const located: { key: string; field: SchemaField; index: number }[] = [];
  let requiredColumnMissing = false;

  for (const [key, field] of Object.entries(schema) as [string, SchemaField][]) {
    const index = headers.indexOf(field.column.trim());
    if (index >= 0) {
      located.push({ key, field, index });
      continue;
    }
    if (field.required) requiredColumnMissing = true;
    errors.push(
      rowError(
        headerRow + 1,
        field.column,
        undefined,
        'missingColumn',
        `not found in the header row`
      )
    );
  }
  if (requiredColumnMissing) return { rows: [], errors };

  const objects = sheetToObjects<Record<string, LocatedValue>>(sheet, {
    headerRow,
    columns: located.map(({ key, index }) => ({
      key,
      column: index,
      parse: (value: ObjectCellValue, row: number) => ({ value, row }),
    })),
  });

  const rows: Output[] = [];
  for (const object of objects) {
    const row = (Object.values(object)[0]?.row ?? 0) + 1;
    const record: Record<string, unknown> = {};
    let valid = true;
    for (const { key, field } of located) {
      const { value: raw } = object[key];
      const check = checkField(field, raw);
      if ('reason' in check) {
        valid = false;
        errors.push(rowError(row, field.column, raw, check.reason, check.detail));
      } else if (check.value !== undefined) {
        record[key] = check.value;
      }
    }
    if (!valid) continue;
    if (!rowSchema) {
      rows.push(record as Output);
      continue;
    }
    const result = runStandardSchema(rowSchema, record);
    if (!result.issues) {
      rows.push(result.value);
      continue;
    }
    for (const issue of result.issues) {
      const key = issueKey(issue);
      const field = typeof key === 'string' ? schema[key] : undefined;
      const column = key === undefined ? '' : (field?.column ?? String(key));
      const value = typeof key === 'string' ? record[key] : record;
      errors.push(rowError(row, column, value, 'invalid', issue.message));
    }
  }
  return { rows, errors };
}
