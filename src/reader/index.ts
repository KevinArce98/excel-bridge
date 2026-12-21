import { extractParts, validateExcelStructure } from '../core/zip-manager';
import type { PartBudget } from '../core/zip-manager';
import { ExcelBridgeError, invalidInput, limitExceeded } from '../core/errors';
import { DEFAULT_READER_LIMITS, resolveLimits } from '../core/reader-limits';
import type { ExcelReaderOptions, ReaderLimitOptions } from '../core/reader-limits';
import { relationshipIdOf, resolvePartPath, toBytes } from '../core/package-paths';
import { parseXml } from './xml';
import type { XmlTree } from './xml';
import type { ExcelBridgeErrorCode } from '../core/errors';
import { EXCEL_LIMITS, isDateNumFmtId } from '../core/date-utils';
import { isRowHeight } from '../core/row-height';
import { BUILT_IN_NUMBER_FORMATS } from '../core/number-formats';
import { ICON_SET, RULE_OPERATORS, THRESHOLD_TYPE, VALIDATION_TYPES } from '../core/rule-names';
import {
  argbToHex,
  extractText,
  isToggleOn,
  padRow,
  parseCell,
  rowIndexOf,
  sharedStringOf,
  toArray,
} from './cells';
import type { SharedFormulaMaster, SharedString } from './cells';
import { colorResolver } from './colors';
import type { ColorResolver } from './colors';
import type { ParsedImage, ReadImagesPart } from './images';
import { isFlag, isOff, parseOptionalPart, sheetRelationshipsOf } from './sheet-parts';
import type { SheetRelationship } from './sheet-parts';
import type { ReadNotesPart } from './notes';
import type { ReadTablesPart } from './tables';
import type { ReadProtectionPart } from './protection';
import { DEFAULT_MARGINS, MAX_OUTLINE_LEVEL, PAPER_SIZES } from '../core/sheet-setup';
import { BORDER_SIDES, BORDER_STYLES } from '../core/borders';
import type { BorderLine, BorderLines, BorderStyleName, ParsedBorder } from '../core/borders';
import type {
  AutoFilter,
  CellStyle,
  CellValidation,
  ExcelErrorValue,
  ConditionalFormat,
  ConditionalFormatStyle,
  ConditionalFormatOperator,
  ConditionalFormatThreshold,
  ConditionalFormatValue,
  DataValidationOperator,
  DataValidationType,
  DefinedNameInput,
  Hyperlink,
  IconSetName,
  Note,
  PageMargins,
  PageSetup,
  RichTextRun,
  SheetLayout,
  SheetProtection,
  SheetState,
  SheetView,
  TableDefinition,
  WorkbookProtection,
} from '../core/types';

interface ParsedCellBase {
  coordinate: string;
  rowIndex: number;
  columnIndex: number;
  formula?: string;
}

export interface ParsedStringCell extends ParsedCellBase {
  type: 'string';
  value: string;
  richText?: RichTextRun[];
}

export interface ParsedNumberCell extends ParsedCellBase {
  type: 'number';
  value: number;
}

export interface ParsedBooleanCell extends ParsedCellBase {
  type: 'boolean';
  value: boolean;
}

export interface ParsedDateCell extends ParsedCellBase {
  type: 'date';
  value: Date;
}

export interface ParsedErrorCell extends ParsedCellBase {
  type: 'error';
  value: ExcelErrorValue | (string & {});
}

export interface ParsedEmptyCell extends ParsedCellBase {
  type: 'empty';
  value: null;
}

export type ParsedCell =
  | ParsedStringCell
  | ParsedNumberCell
  | ParsedBooleanCell
  | ParsedDateCell
  | ParsedErrorCell
  | ParsedEmptyCell;

export type ParsedRow = ParsedCell[];

export interface ParsedSheet extends SheetLayout {
  name: string;
  view?: SheetView;
  pageSetup?: PageSetup;
  data: ParsedRow[];
  validations: CellValidation[];
  state?: Exclude<SheetState, 'visible'>;
  styles?: Record<string, CellStyle<ParsedBorder>>;
  mergeCells?: string[];
  conditionalFormats?: ConditionalFormat[];
  autoFilter?: AutoFilter;
  hyperlinks?: Hyperlink[];
  images?: ParsedImage[];
  notes?: Note[];
  tables?: TableDefinition[];
  protection?: SheetProtection;
}

export interface ParsedWorkbook {
  sheets: ParsedSheet[];
  definedNames?: DefinedNameInput[];
  protection?: WorkbookProtection;
  date1904?: boolean;
  metadata: {
    created?: string;
    modified?: string;
    creator?: string;
    title?: string;
    subject?: string;
  };
}

const isBorderStyleName = (style: unknown): style is BorderStyleName =>
  BORDER_STYLES.includes(style as BorderStyleName);

type RawBorder =
  | (Partial<Record<(typeof BORDER_SIDES)[number] | 'diagonal', RawBorderSide>> & {
      diagonalUp?: string;
      diagonalDown?: string;
    })
  | undefined;

interface RawBorderSide {
  style?: string;
  color?: XmlTree;
}

interface DecodedFont {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string;
  size?: number;
  name?: string;
}

interface DecodedFill {
  fgColor?: string;
  patternType?: string;
}

interface DecodedXf {
  fontId: number;
  fillId: number;
  borderId: number;
  numFmtId: number;
  alignment?: {
    horizontal?: 'left' | 'center' | 'right';
    vertical?: 'top' | 'middle' | 'bottom';
    wrapText?: boolean;
    textRotation?: number;
    indent?: number;
    shrinkToFit?: boolean;
  };
  protection?: Pick<CellStyle, 'locked' | 'hidden'>;
}

interface StyleSheetData {
  fonts: DecodedFont[];
  fills: DecodedFill[];
  borders: (ParsedBorder | undefined)[];
  customFormats: Record<number, string>;
  cellXfs: DecodedXf[];
  dateStyles: Set<number>;
  date1904: boolean;
  dxfs: ConditionalFormatStyle[];
  color: ColorResolver;
}

export { DEFAULT_READER_LIMITS };
export type { ExcelReaderOptions };

const MAX_COLUMN_WIDTH = 255;

const MARGIN_SIDES: (keyof PageMargins)[] = ['left', 'right', 'top', 'bottom', 'header', 'footer'];

const PAPER_SIZE_NAMES = new Map<number, PageSetup['paperSize']>(
  Object.entries(PAPER_SIZES).map(([name, code]) => [code, name as PageSetup['paperSize']])
);

const VERTICAL_TEXT = 255;

const rotationDegrees = (code: number): number | undefined =>
  code === VERTICAL_TEXT || (code > 0 && code <= 90)
    ? code
    : code > 90 && code <= 180
      ? 90 - code
      : undefined;

const thresholdOf = (cfvo: XmlTree | undefined): ConditionalFormatThreshold | undefined => {
  const type = cfvo?.type;
  if (type === 'min' || type === 'max') return { type };
  const raw = cfvo?.val === undefined ? '' : String(cfvo.val);
  if (!THRESHOLD_TYPE.test(type) || raw === '') return undefined;
  const number = Number(raw);
  return {
    type,
    value: type !== 'formula' && raw.trim() !== '' && Number.isFinite(number) ? number : raw,
  };
};

const STRUCTURAL_PARTS = new Set([
  '[Content_Types].xml',
  '_rels/.rels',
  'xl/workbook.xml',
  'xl/_rels/workbook.xml.rels',
  'xl/sharedStrings.xml',
  'xl/styles.xml',
  'docProps/app.xml',
  'docProps/core.xml',
  'xl/theme/theme1.xml',
]);

const copyBorder = (border: ParsedBorder): ParsedBorder => {
  if (border === true) return true;
  const copy: BorderLines = { ...border };
  for (const side of [...BORDER_SIDES, 'diagonal'] as const) {
    const line = border[side];
    if (line) copy[side] = { ...line };
  }
  return copy;
};

const copyCellStyle = (style: CellStyle<ParsedBorder>): CellStyle<ParsedBorder> =>
  style.border === undefined ? { ...style } : { ...style, border: copyBorder(style.border) };

const splitOutsideQuotes = (text: string): string[] => {
  const parts: string[] = [];
  let current = '';
  let quoted = false;
  for (const character of text) {
    if (character === "'") quoted = !quoted;
    if (character === ',' && !quoted) {
      parts.push(current);
      current = '';
    } else {
      current += character;
    }
  }
  parts.push(current);
  return parts;
};

const withoutSheetPrefix = (reference: string): string =>
  reference.slice(reference.lastIndexOf('!') + 1).replace(/\$/g, '');

const printSettingsFrom = (name: string, value: string): PageSetup => {
  const references = splitOutsideQuotes(value).map(withoutSheetPrefix);
  if (name === '_xlnm.Print_Area') return { printArea: references.join(',') };
  const setup: PageSetup = {};
  for (const reference of references) {
    if (/^\d+:\d+$/.test(reference)) setup.printTitleRows = reference;
    else if (/^[A-Za-z]+:[A-Za-z]+$/.test(reference)) setup.printTitleColumns = reference;
  }
  return setup;
};

const relsPathFor = (partPath: string): string =>
  partPath.replace(/[^/]+$/, name => `_rels/${name}.rels`);

const readerPart = <Part extends { kind: string }>(
  value: unknown,
  kind: Part['kind'],
  option: string
): Part | undefined => {
  if (value === undefined) return undefined;
  if ((value as Part | null)?.kind !== kind) {
    throw invalidInput(`Create ${option} with ${kind}() from excel-bridge`);
  }
  return value as Part;
};

const failureCode = (error: unknown): ExcelBridgeErrorCode =>
  error instanceof ExcelBridgeError && error.code !== 'INVALID_INPUT' ? error.code : 'INVALID_FILE';

const parsePart = (path: string, xml: string): XmlTree => {
  try {
    return parseXml(xml);
  } catch (error) {
    throw new ExcelBridgeError(failureCode(error), `${path}: ${(error as Error).message}`, {
      cause: error,
    });
  }
};

const loadParts = (
  buffer: Uint8Array,
  files: Record<string, string>,
  paths: string[],
  budget: PartBudget
): void => {
  const wanted = new Set(paths.filter(path => !(path in files)));
  if (wanted.size === 0) return;
  Object.assign(
    files,
    extractParts(buffer, path => wanted.has(path), budget)
  );
};

export class ExcelReader {
  private limits: Required<ReaderLimitOptions>;
  private images?: ReadImagesPart;
  private notes?: ReadNotesPart;
  private tables?: ReadTablesPart;
  private protection?: ReadProtectionPart;

  constructor(options?: ExcelReaderOptions) {
    this.limits = resolveLimits(options);
    this.images = readerPart<ReadImagesPart>(options?.images, 'readImages', 'images');
    this.notes = readerPart<ReadNotesPart>(options?.notes, 'readNotes', 'notes');
    this.tables = readerPart<ReadTablesPart>(options?.tables, 'readTables', 'tables');
    this.protection = readerPart<ReadProtectionPart>(
      options?.protection,
      'readProtection',
      'protection'
    );
  }

  async parseFromFile(file: File): Promise<ParsedWorkbook> {
    const buffer = new Uint8Array(await file.arrayBuffer());
    return this.parseFromBuffer(buffer);
  }

  parseFromBuffer(input: Uint8Array | ArrayBuffer): ParsedWorkbook {
    const buffer = toBytes(input);
    try {
      const budget: PartBudget = { ...this.limits, total: 0 };
      const files = extractParts(buffer, path => STRUCTURAL_PARTS.has(path), budget);

      if (!files['xl/workbook.xml']) {
        throw new ExcelBridgeError('INVALID_FILE', 'Invalid Excel file structure');
      }

      const workbook = parsePart('xl/workbook.xml', files['xl/workbook.xml']);
      const workbookProtection = this.protection?.workbook(workbook.workbook?.workbookProtection);
      const sharedStrings = this.parseSharedStrings(files);
      const styleSheet = this.parseStyleSheet(files);
      styleSheet.date1904 = isFlag(workbook.workbook?.workbookPr?.date1904);
      const relMap = this.parseWorkbookRels(files);

      const sheets: ParsedSheet[] = [];
      const sheetElements = toArray(workbook.workbook?.sheets?.sheet);
      if (sheetElements.length > this.limits.maxSheets) {
        throw limitExceeded(
          'maxSheets',
          this.limits.maxSheets,
          `Workbook has ${sheetElements.length} sheets`
        );
      }
      const sheetPaths = sheetElements.map((sheetElement, index) =>
        this.resolveSheetPath(sheetElement, relMap, index)
      );
      const presentPaths = sheetPaths.filter((path): path is string => path !== undefined);
      loadParts(
        buffer,
        files,
        presentPaths.flatMap(path => [path, relsPathFor(path)]),
        budget
      );
      const sheetRelationships = sheetPaths.map(path =>
        path ? sheetRelationshipsOf(path, files[relsPathFor(path)]) : []
      );
      const wantedKinds = new Set([
        ...(this.notes?.relationships ?? []),
        ...(this.tables?.relationships ?? []),
      ]);
      loadParts(
        buffer,
        files,
        sheetRelationships
          .flat()
          .filter(relationship => wantedKinds.has(relationship.kind))
          .map(relationship => relationship.target),
        budget
      );

      if (!validateExcelStructure(files, sheetPaths)) {
        throw new ExcelBridgeError('INVALID_FILE', 'Invalid Excel file structure');
      }

      const cellBudget = { cells: 0 };
      const sheetsByPosition: Array<ParsedSheet | undefined> = [];

      sheetElements.forEach((sheetElement, index) => {
        const sheetName = sheetElement.name ?? `Sheet${index + 1}`;
        const sheetPath = sheetPaths[index];

        if (sheetPath && files[sheetPath]) {
          const sheetData = this.parseSheet(
            sheetPath,
            files[sheetPath],
            sharedStrings,
            styleSheet,
            cellBudget,
            files[relsPathFor(sheetPath)],
            sheetRelationships[index],
            files
          );
          const state = sheetElement.state;
          const sheet: ParsedSheet = {
            name: String(sheetName),
            ...(state === 'hidden' || state === 'veryHidden' ? { state } : {}),
            ...sheetData,
          };
          sheets.push(sheet);
          sheetsByPosition[index] = sheet;
        }
      });

      this.images?.read({ bytes: buffer, files, sheetPaths, budget }).forEach((images, index) => {
        const sheet = sheetsByPosition[index];
        if (sheet && images) sheet.images = images;
      });

      const definedNames = this.applyDefinedNames(
        workbook.workbook?.definedNames?.definedName,
        sheetElements.map((element, index) => String(element.name ?? `Sheet${index + 1}`)),
        sheetsByPosition
      );

      return {
        sheets,
        ...(definedNames.length > 0 ? { definedNames } : {}),
        ...(workbookProtection ? { protection: workbookProtection } : {}),
        ...(styleSheet.date1904 ? { date1904: true } : {}),
        metadata: this.extractMetadata(files),
      };
    } catch (error) {
      throw new ExcelBridgeError(
        failureCode(error),
        `Failed to parse Excel file: ${error instanceof Error ? error.message : 'Unknown error'}`,
        {
          cause: error,
          limit: error instanceof ExcelBridgeError ? error.limit : undefined,
        }
      );
    }
  }

  private applyDefinedNames(
    rawNames: unknown,
    sheetNames: string[],
    sheetsByPosition: Array<ParsedSheet | undefined>
  ): DefinedNameInput[] {
    const names: DefinedNameInput[] = [];
    for (const entry of toArray(rawNames as XmlTree | XmlTree[] | undefined)) {
      const name = typeof entry === 'object' && entry !== null ? entry.name : undefined;
      const value = extractText(entry);
      if (typeof name !== 'string' || !value) continue;
      const localSheetId = Number(entry.localSheetId);
      const scoped = Number.isInteger(localSheetId) && localSheetId >= 0;
      const sheet = scoped ? sheetsByPosition[localSheetId] : undefined;

      if (name === '_xlnm.Print_Area' || name === '_xlnm.Print_Titles') {
        if (sheet) Object.assign((sheet.pageSetup ??= {}), printSettingsFrom(name, value));
        continue;
      }
      if (name.startsWith('_xlnm.')) continue;

      names.push({
        name,
        refersTo: value,
        ...(scoped && sheetNames[localSheetId] !== undefined
          ? { sheet: sheetNames[localSheetId] }
          : {}),
        ...(isFlag(entry.hidden) ? { hidden: true } : {}),
      });
    }
    return names;
  }

  private parseRelationships(path: string, relsXml?: string): Record<string, string> {
    const map: Record<string, string> = Object.create(null);
    if (!relsXml) return map;

    const parsed = parsePart(path, relsXml);
    for (const rel of toArray(parsed.Relationships?.Relationship)) {
      if (!rel.Id || !rel.Target) continue;
      map[String(rel.Id)] = String(rel.Target);
    }

    return map;
  }

  private parseWorkbookRels(files: Record<string, string>): Record<string, string> {
    const path = 'xl/_rels/workbook.xml.rels';
    const map = this.parseRelationships(path, files[path]);

    for (const [id, target] of Object.entries(map)) {
      map[id] = resolvePartPath('xl', target);
    }

    return map;
  }

  private resolveSheetPath(
    sheetElement: any,
    relMap: Record<string, string>,
    index: number
  ): string | undefined {
    const rId = relationshipIdOf(sheetElement);
    if (rId !== undefined && relMap[rId]) {
      return relMap[rId];
    }

    const sheetId = sheetElement.sheetId ?? index + 1;
    return `xl/worksheets/sheet${sheetId}.xml`;
  }

  private parseSharedStrings(files: Record<string, string>): SharedString[] {
    const sharedStringsXml = files['xl/sharedStrings.xml'];
    if (!sharedStringsXml) {
      return [];
    }

    const parsed = parsePart('xl/sharedStrings.xml', sharedStringsXml);
    return toArray(parsed.sst?.si).map(sharedStringOf);
  }

  private parseStyleSheet(files: Record<string, string>): StyleSheetData {
    const result: StyleSheetData = {
      fonts: [],
      fills: [],
      borders: [],
      customFormats: {},
      cellXfs: [],
      dateStyles: new Set(),
      date1904: false,
      dxfs: [],
      color: colorResolver(undefined, files['xl/theme/theme1.xml']),
    };

    const stylesXml = files['xl/styles.xml'];
    if (!stylesXml) return result;

    const parsed = parsePart('xl/styles.xml', stylesXml);
    const styleSheet = parsed.styleSheet;
    if (!styleSheet) return result;
    const color = colorResolver(styleSheet, files['xl/theme/theme1.xml']);
    result.color = color;

    for (const fmt of toArray(styleSheet.numFmts?.numFmt)) {
      if (fmt.numFmtId !== undefined && fmt.formatCode !== undefined) {
        result.customFormats[Number(fmt.numFmtId)] = String(fmt.formatCode);
      }
    }

    result.fonts = toArray(styleSheet.fonts?.font).map((font: any) =>
      typeof font === 'object' && font !== null
        ? {
            bold: isToggleOn(font.b),
            italic: isToggleOn(font.i),
            underline: isToggleOn(font.u),
            strike: isToggleOn(font.strike),
            color: color(font.color),
            size: font.sz?.val !== undefined ? Number(font.sz.val) : undefined,
            name: font.name?.val !== undefined ? String(font.name.val) : undefined,
          }
        : {}
    );

    result.fills = toArray(styleSheet.fills?.fill).map((fill: any) => {
      const patternFill = fill?.patternFill;
      return {
        patternType: patternFill?.patternType,
        fgColor: color(patternFill?.fgColor),
      };
    });

    result.borders = toArray(styleSheet.borders?.border).map(border =>
      this.decodeBorder(border, color)
    );

    const xfs = toArray(styleSheet.cellXfs?.xf);
    result.cellXfs = xfs.map((xf: any) => {
      const alignment = xf?.alignment;
      const protection = xf?.protection;
      const locked = isOff(protection?.locked);
      const hidden = isFlag(protection?.hidden);
      return {
        fontId: xf?.fontId !== undefined ? Number(xf.fontId) : 0,
        fillId: xf?.fillId !== undefined ? Number(xf.fillId) : 0,
        borderId: xf?.borderId !== undefined ? Number(xf.borderId) : 0,
        numFmtId: xf?.numFmtId !== undefined ? Number(xf.numFmtId) : 0,
        alignment: alignment
          ? {
              horizontal: alignment.horizontal,
              vertical: alignment.vertical === 'center' ? 'middle' : alignment.vertical,
              wrapText: isFlag(alignment.wrapText),
              textRotation: rotationDegrees(Number(alignment.textRotation)),
              indent: Number(alignment.indent),
              shrinkToFit: isFlag(alignment.shrinkToFit),
            }
          : undefined,
        protection:
          locked || hidden
            ? { ...(locked ? { locked: false } : {}), ...(hidden ? { hidden: true } : {}) }
            : undefined,
      };
    });

    result.cellXfs.forEach((xf, index) => {
      if (isDateNumFmtId(xf.numFmtId, result.customFormats)) {
        result.dateStyles.add(index);
      }
    });

    result.dxfs = toArray(styleSheet.dxfs?.dxf).map((dxf: any) => {
      const style: ConditionalFormatStyle = {};
      const font = dxf?.font;
      if (font) {
        if (isToggleOn(font.b)) style.bold = true;
        if (isToggleOn(font.i)) style.italic = true;
        const fontColor = color(font.color);
        if (fontColor) style.color = fontColor;
      }
      const background = color(dxf?.fill?.patternFill?.bgColor);
      if (background) style.background = background;
      return style;
    });

    return result;
  }

  private decodeBorder(border: RawBorder, color: ColorResolver): ParsedBorder | undefined {
    const lines: BorderLines = {};
    let plain = 0;
    for (const side of [...BORDER_SIDES, 'diagonal'] as const) {
      const { style, color: sideColor } = border?.[side] ?? {};
      if (!isBorderStyleName(style)) continue;
      const line: BorderLine = { style };
      const hex = color(sideColor) ?? '#000000';
      if (hex.toUpperCase() !== '#000000') line.color = hex;
      lines[side] = line;
      if (style === 'thin' && !line.color && side !== 'diagonal') plain++;
    }
    const up = isFlag(border?.diagonalUp);
    const down = isFlag(border?.diagonalDown);
    if (lines.diagonal && (up || down)) {
      if (up) lines.diagonalUp = true;
      if (down) lines.diagonalDown = true;
    } else {
      delete lines.diagonal;
    }
    return plain === 4 && !lines.diagonal
      ? true
      : Object.keys(lines).length > 0
        ? lines
        : undefined;
  }

  private decodeCellStyle(
    styleIndex: number | undefined,
    styleSheet: StyleSheetData
  ): CellStyle<ParsedBorder> | undefined {
    if (styleIndex === undefined) return undefined;

    const xf = styleSheet.cellXfs[styleIndex];
    if (!xf) return undefined;

    const numberFormat =
      styleSheet.customFormats[xf.numFmtId] ?? BUILT_IN_NUMBER_FORMATS[xf.numFmtId];
    const isPlainDate =
      styleSheet.dateStyles.has(styleIndex) &&
      !numberFormat &&
      !xf.fontId &&
      !xf.fillId &&
      !xf.borderId &&
      !xf.alignment &&
      !xf.protection;
    if (isPlainDate) return undefined;

    const font = styleSheet.fonts[xf.fontId];
    const fill = styleSheet.fills[xf.fillId];
    const border = styleSheet.borders[xf.borderId];

    const style: CellStyle<ParsedBorder> = {};

    if (font?.bold) style.bold = true;
    if (font?.italic) style.italic = true;
    if (font?.underline) style.underline = true;
    if (font?.strike) style.strike = true;
    if (font?.color) style.color = font.color;
    if (font?.size) style.fontSize = font.size;
    if (font?.name) style.fontName = font.name;

    if (fill?.patternType === 'solid' && fill.fgColor) {
      style.background = fill.fgColor;
    }

    if (border) style.border = border;

    if (xf.alignment) {
      const {
        horizontal,
        vertical,
        wrapText,
        textRotation,
        indent = 0,
        shrinkToFit,
      } = xf.alignment;
      if (horizontal) style.align = horizontal;
      if (vertical) style.verticalAlign = vertical;
      if (textRotation) style.textRotation = textRotation;
      if (wrapText) style.wrapText = true;
      if (Number.isInteger(indent) && indent > 0 && indent <= 250) style.indent = indent;
      if (shrinkToFit) style.shrinkToFit = true;
    }

    if (numberFormat) style.numberFormat = numberFormat;
    Object.assign(style, xf.protection);

    return Object.keys(style).length > 0 ? style : undefined;
  }

  private parseSheet(
    sheetPath: string,
    sheetXml: string,
    sharedStrings: SharedString[],
    styleSheet: StyleSheetData,
    cellBudget: { cells: number },
    relsXml: string | undefined,
    relationships: SheetRelationship[],
    files: Record<string, string>
  ): Omit<ParsedSheet, 'name'> {
    const parsed = parsePart(sheetPath, sheetXml);
    const worksheet = parsed.worksheet;

    const rows = toArray(worksheet?.sheetData?.row);
    const validations = toArray(worksheet?.dataValidations?.dataValidation);

    const parsedValidations = validations
      .map((validation: any) => this.parseValidation(validation))
      .filter((validation): validation is CellValidation => validation !== undefined);

    const data: ParsedRow[] = [];
    const styles: Record<string, CellStyle<ParsedBorder>> = {};
    const decodedStyles = new Map<number, CellStyle<ParsedBorder> | undefined>();
    const rowHeights: Record<number, number> = {};
    const rowOutlineLevels: Record<number, number> = {};
    const sharedFormulas = new Map<string, SharedFormulaMaster>();
    const hiddenRows: number[] = [];
    let previousRow = -1;

    for (const rowElement of rows) {
      const rowIndex = rowIndexOf(rowElement, previousRow);
      previousRow = rowIndex;

      const outlineLevel = Number(rowElement.outlineLevel);
      if (Number.isInteger(outlineLevel) && outlineLevel > 0 && outlineLevel <= MAX_OUTLINE_LEVEL) {
        rowOutlineLevels[rowIndex] = outlineLevel;
      }

      const height = Number(rowElement.ht);
      if (isFlag(rowElement.customHeight) && isRowHeight(height)) rowHeights[rowIndex] = height;
      if (isFlag(rowElement.hidden)) hiddenRows.push(rowIndex);

      const cells = toArray(rowElement.c);
      if (cells.length === 0) continue;

      const rowData: ParsedRow = data[rowIndex] ?? [];
      const widthBefore = rowData.length;
      let previousColumn = -1;

      for (const cell of cells) {
        const parsedCell = parseCell(
          cell,
          rowIndex,
          previousColumn,
          sharedStrings,
          styleSheet,
          sharedFormulas
        );
        previousColumn = parsedCell.columnIndex;
        rowData[previousColumn] = parsedCell;

        if (cell.s !== undefined) {
          const styleIndex = Number(cell.s);
          if (!decodedStyles.has(styleIndex)) {
            decodedStyles.set(styleIndex, this.decodeCellStyle(styleIndex, styleSheet));
          }
          const decodedStyle = decodedStyles.get(styleIndex);
          if (decodedStyle) {
            styles[`${rowIndex}-${previousColumn}`] = copyCellStyle(decodedStyle);
          }
        }
      }

      cellBudget.cells += rowData.length - widthBefore;
      if (cellBudget.cells > this.limits.maxCells) {
        throw limitExceeded(
          'maxCells',
          this.limits.maxCells,
          `Workbook has at least ${cellBudget.cells} cells, counting the empty cells that pad rows`
        );
      }

      padRow(rowData, rowIndex);

      data[rowIndex] = rowData;
    }

    const mergeCells = toArray(worksheet?.mergeCells?.mergeCell)
      .map((m: any) => (m?.ref !== undefined ? String(m.ref) : undefined))
      .filter((ref): ref is string => ref !== undefined);

    const freezePane = this.parseFreezePane(worksheet);
    const columns = this.parseColumns(worksheet);
    const view = this.parseSheetView(worksheet, styleSheet.color);
    const pageSetup = this.parsePageSetup(worksheet);
    const conditionalFormats = this.parseConditionalFormats(worksheet, styleSheet);
    const autoFilterRef = worksheet?.autoFilter?.ref;
    const hyperlinks = this.parseHyperlinks(worksheet, relsPathFor(sheetPath), relsXml);
    const notes = this.notes?.read(worksheet, relationships, files) ?? [];
    const tables = this.tables?.read(worksheet, relationships, files) ?? [];
    const protection = this.protection?.sheet(worksheet?.sheetProtection);

    return {
      data,
      validations: parsedValidations,
      ...(Object.keys(styles).length > 0 ? { styles } : {}),
      ...(mergeCells.length > 0 ? { mergeCells } : {}),
      ...(freezePane ? { freezePane } : {}),
      ...columns,
      ...(Object.keys(rowHeights).length > 0 ? { rowHeights } : {}),
      ...(hiddenRows.length > 0 ? { hiddenRows } : {}),
      ...(Object.keys(rowOutlineLevels).length > 0 ? { rowOutlineLevels } : {}),
      ...(view ? { view } : {}),
      ...(pageSetup ? { pageSetup } : {}),
      ...(conditionalFormats.length > 0 ? { conditionalFormats } : {}),
      ...(autoFilterRef !== undefined ? { autoFilter: { range: String(autoFilterRef) } } : {}),
      ...(hyperlinks.length > 0 ? { hyperlinks } : {}),
      ...(notes.length > 0 ? { notes } : {}),
      ...(tables.length > 0 ? { tables } : {}),
      ...(protection ? { protection } : {}),
    };
  }

  private parseValidation(validation: any): CellValidation | undefined {
    const type = validation?.type;
    if (!VALIDATION_TYPES.has(type) || validation.sqref === undefined) return undefined;

    const formula1 =
      validation.formula1 !== undefined ? extractText(validation.formula1) : undefined;
    const formula2 =
      validation.formula2 !== undefined ? extractText(validation.formula2) : undefined;
    const base = {
      range: String(validation.sqref),
      type: type as DataValidationType,
      allowBlank: isFlag(validation.allowBlank),
    };

    if (type === 'list') return formula1 === undefined ? undefined : { ...base, formula1 };

    return {
      ...base,
      ...(RULE_OPERATORS.has(validation.operator)
        ? { operator: validation.operator as DataValidationOperator }
        : {}),
      ...(formula1 !== undefined ? { formula1 } : {}),
      ...(formula2 !== undefined ? { formula2 } : {}),
    };
  }

  private parseHyperlinks(worksheet: any, relsPath: string, relsXml?: string): Hyperlink[] {
    const entries = toArray(worksheet?.hyperlinks?.hyperlink);
    if (entries.length === 0) return [];

    const targets = entries.some(entry => relationshipIdOf(entry) !== undefined)
      ? this.parseRelationships(relsPath, relsXml)
      : {};

    const links: Hyperlink[] = [];
    for (const entry of entries) {
      if (entry?.ref === undefined) continue;

      const range = String(entry.ref);
      const location = entry.location !== undefined ? String(entry.location) : undefined;
      const extras = {
        ...(entry.tooltip !== undefined ? { tooltip: String(entry.tooltip) } : {}),
        ...(entry.display !== undefined ? { display: String(entry.display) } : {}),
      };
      const rId = relationshipIdOf(entry);

      if (rId !== undefined) {
        const target = targets[rId];
        if (target === undefined) continue;
        links.push({ range, url: location ? `${target}#${location}` : target, ...extras });
      } else if (location) {
        links.push({ range, location, ...extras });
      }
    }

    return links;
  }

  private parseConditionalFormats(worksheet: any, styleSheet: StyleSheetData): ConditionalFormat[] {
    const formats: ConditionalFormat[] = [];

    for (const block of toArray(worksheet?.conditionalFormatting)) {
      const range = block?.sqref !== undefined ? String(block.sqref) : '';
      if (!range) continue;

      for (const rule of toArray(block?.cfRule)) {
        const cf = this.parseCfRule(rule, range, styleSheet);
        if (cf) formats.push(cf);
      }
    }

    return formats;
  }

  private parseCfRule(
    rule: any,
    range: string,
    styleSheet: StyleSheetData
  ): ConditionalFormat | undefined {
    const type = rule?.type;

    if (type === 'dataBar') {
      const bar = rule?.dataBar;
      const [min, max] = toArray(bar?.cfvo).map(thresholdOf);
      const color = bar?.color?.rgb;
      if (!min || !max || color === undefined) return undefined;
      return {
        type,
        range,
        color: argbToHex(String(color)),
        ...(min.type === 'min' ? {} : { min }),
        ...(max.type === 'max' ? {} : { max }),
        ...(isOff(bar.showValue) ? { showValue: false } : {}),
      };
    }

    if (type === 'iconSet') {
      const set = rule?.iconSet;
      const iconSet = String(set?.iconSet ?? '3TrafficLights1');
      const thresholds = toArray(set?.cfvo).map(thresholdOf);
      const complete = thresholds.length === Number(iconSet[0]) && thresholds.every(Boolean);
      if (!ICON_SET.test(iconSet) || !complete) return undefined;
      return {
        type,
        range,
        iconSet: iconSet as IconSetName,
        thresholds: thresholds as ConditionalFormatThreshold[],
        ...(isFlag(set?.reverse) ? { reverse: true } : {}),
        ...(isOff(set?.showValue) ? { showValue: false } : {}),
      };
    }

    if (type === 'colorScale') {
      const colors = toArray(rule?.colorScale?.color)
        .map(styleSheet.color)
        .filter((c): c is string => c !== undefined);
      if (colors.length === 2 || colors.length === 3) {
        return {
          type: 'colorScale',
          range,
          colors: colors as [string, string] | [string, string, string],
        };
      }
      return undefined;
    }

    const style = styleSheet.dxfs[Number(rule?.dxfId ?? -1)] ?? {};

    if (type === 'expression') {
      return { type: 'expression', range, formula: extractText(rule?.formula), style };
    }

    if (type === 'cellIs') {
      const formulas = toArray(rule?.formula).map((f: any) => this.parseCfValue(f));
      return {
        type: 'cellValue',
        range,
        operator: rule?.operator as ConditionalFormatOperator,
        value: formulas[0],
        ...(formulas.length > 1 ? { value2: formulas[1] } : {}),
        style,
      };
    }

    return undefined;
  }

  private parseCfValue(raw: any): ConditionalFormatValue {
    const text = extractText(raw);
    if (text.length >= 2 && text.startsWith('"') && text.endsWith('"')) {
      return text.slice(1, -1).replace(/""/g, '"');
    }
    const num = Number(text);
    if (text.trim() !== '' && Number.isFinite(num)) return num;
    return { formula: text };
  }

  private parseFreezePane(worksheet: any): { row?: number; col?: number } | undefined {
    const sheetViews = toArray(worksheet?.sheetViews?.sheetView);
    const pane = sheetViews[0]?.pane;
    if (!pane || (pane.state !== 'frozen' && pane.state !== 'frozenSplit')) return undefined;

    const col = pane.xSplit !== undefined ? Number(pane.xSplit) : 0;
    const row = pane.ySplit !== undefined ? Number(pane.ySplit) : 0;
    if (!col && !row) return undefined;

    return { ...(row ? { row } : {}), ...(col ? { col } : {}) };
  }

  private parseColumns(
    worksheet: any
  ): Pick<ParsedSheet, 'columnWidths' | 'hiddenColumns' | 'columnOutlineLevels'> {
    const cols = toArray(worksheet?.cols?.col);
    if (cols.length === 0) return {};

    const widths: number[] = [];
    const hidden = new Set<number>();
    const outlineLevels: Record<number, number> = {};
    cols.forEach((col: any) => {
      const min = Math.max(Number(col.min) - 1, 0);
      const max = Math.min(Number(col.max) - 1, EXCEL_LIMITS.MAX_COLS - 1);
      const width = Number(col.width);
      const outlineLevel = Number(col.outlineLevel);
      const hasOutline =
        Number.isInteger(outlineLevel) && outlineLevel > 0 && outlineLevel <= MAX_OUTLINE_LEVEL;
      const keepsWidth =
        Number.isFinite(width) &&
        width >= 0 &&
        width <= MAX_COLUMN_WIDTH &&
        (!hasOutline || isFlag(col.customWidth));
      for (let c = min; c <= max; c++) {
        if (keepsWidth) widths[c] = width;
        if (isFlag(col.hidden)) hidden.add(c);
        if (hasOutline) outlineLevels[c] = outlineLevel;
      }
    });

    return {
      columnWidths: widths,
      ...(hidden.size > 0 ? { hiddenColumns: [...hidden].sort((a, b) => a - b) } : {}),
      ...(Object.keys(outlineLevels).length > 0 ? { columnOutlineLevels: outlineLevels } : {}),
    };
  }

  private parseSheetView(
    worksheet: XmlTree | undefined,
    color: ColorResolver
  ): SheetView | undefined {
    const sheetView = toArray(worksheet?.sheetViews?.sheetView)[0];
    const view: SheetView = {};
    const tabColor = color(worksheet?.sheetPr?.tabColor);
    if (tabColor) view.tabColor = tabColor;
    if (isFlag(sheetView?.rightToLeft)) view.rightToLeft = true;
    if (sheetView?.showGridLines === '0' || sheetView?.showGridLines === 'false') {
      view.showGridLines = false;
    }
    const zoom = Number(sheetView?.zoomScale);
    if (Number.isInteger(zoom) && zoom >= 10 && zoom <= 400 && zoom !== 100) view.zoom = zoom;
    return Object.keys(view).length > 0 ? view : undefined;
  }

  private parsePageSetup(worksheet: XmlTree | undefined): PageSetup | undefined {
    const setup: PageSetup = {};
    const printOptions = worksheet?.printOptions;
    if (isFlag(printOptions?.horizontalCentered)) setup.horizontalCentered = true;
    if (isFlag(printOptions?.verticalCentered)) setup.verticalCentered = true;
    if (isFlag(printOptions?.gridLines)) setup.printGridLines = true;

    const margins = worksheet?.pageMargins;
    if (margins && typeof margins === 'object') {
      const parsed: PageMargins = {};
      for (const side of MARGIN_SIDES) {
        const value = Number(margins[side]);
        if (Number.isFinite(value) && value >= 0) parsed[side] = value;
      }
      const isDefault = MARGIN_SIDES.every(side => parsed[side] === DEFAULT_MARGINS[side]);
      if (Object.keys(parsed).length > 0 && !isDefault) setup.margins = parsed;
    }

    const page = worksheet?.pageSetup;
    if (page && typeof page === 'object') {
      if (page.orientation === 'landscape') setup.orientation = 'landscape';
      const paperSize = Number(page.paperSize);
      if (Number.isInteger(paperSize) && paperSize >= 1 && paperSize <= 118) {
        setup.paperSize = PAPER_SIZE_NAMES.get(paperSize) ?? paperSize;
      }
      const scale = Number(page.scale);
      if (Number.isInteger(scale) && scale >= 10 && scale <= 400 && scale !== 100)
        setup.scale = scale;
      if (isFlag(worksheet?.sheetPr?.pageSetUpPr?.fitToPage)) {
        setup.fitToWidth = page.fitToWidth !== undefined ? Number(page.fitToWidth) : 1;
        setup.fitToHeight = page.fitToHeight !== undefined ? Number(page.fitToHeight) : 1;
      }
    }

    const header = extractText(worksheet?.headerFooter?.oddHeader);
    const footer = extractText(worksheet?.headerFooter?.oddFooter);
    if (header) setup.header = header;
    if (footer) setup.footer = footer;

    return Object.keys(setup).length > 0 ? setup : undefined;
  }

  private extractMetadata(files: Record<string, string>): ParsedWorkbook['metadata'] {
    const metadata: ParsedWorkbook['metadata'] = {};

    const properties = parseOptionalPart(files['docProps/app.xml'])?.Properties;
    if (properties) {
      metadata.creator = properties.Creator;
      metadata.created = properties.Created;
      metadata.modified = properties.Modified;
    }

    const core = parseOptionalPart(files['docProps/core.xml'])?.coreProperties;
    if (core) {
      metadata.creator = extractText(core['dc:creator']) || metadata.creator;
      metadata.created = extractText(core['dcterms:created']) || metadata.created;
      metadata.modified = extractText(core['dcterms:modified']) || metadata.modified;
      metadata.title = extractText(core['dc:title']) || undefined;
      metadata.subject = extractText(core['dc:subject']) || undefined;
    }

    return metadata;
  }
}

export const parseExcel = (
  buffer: Uint8Array | ArrayBuffer,
  options?: ExcelReaderOptions
): ParsedWorkbook => {
  const reader = new ExcelReader(options);
  return reader.parseFromBuffer(buffer);
};
