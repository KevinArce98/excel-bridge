import { invalidInput } from '../core/errors';
import { ExcelReader } from '../reader';
import type { ExcelReaderOptions, ParsedCell, ParsedWorkbook } from '../reader';
import { readImages } from '../reader/images';
import { readNotes } from '../reader/notes';
import { readProtection } from '../reader/protection';
import { readTables } from '../reader/tables';
import { restoreImage } from '../images';
import { rowIndexes } from '../core/rows';
import { ExcelWriter } from '../writer';
import { parseRange, formatRange, quoteSheetName } from '../core/cell-ref';
import { EXCEL_LIMITS, validateColIndex, validateRowIndex } from '../core/date-utils';
import { validateSheetName } from '../core/sheet-name';
import { isExcelErrorValue } from '../core/cells';
import { prepareLayout } from '../core/sheet-layout';
import { definedNames, pageSetup, sheetView } from '../setup';
import { note } from '../notes';
import type { NoteOptions } from '../notes';
import { isOpenTableRange, table } from '../tables';
import { tableStyle } from '../tables/styles';
import { isSameSheet } from '../core/shift';
import { isTableStyle, splitSheetReference } from '../core/rule-names';
import { sheetProtection, workbookProtection } from '../protection';
import { HYPERLINK_STYLE, prepareHyperlink } from '../core/hyperlinks';
import {
  AutoFilter,
  CellValue,
  FormulaResult,
  CellValidation,
  CellStyle,
  ConditionalFormat,
  DefinedNameInput,
  Hyperlink,
  Note,
  PageSetup,
  PivotTableDefinition,
  PivotTableOptions,
  SheetProtection,
  SheetState,
  SheetView,
  TableDefinition,
  TableOptions,
  ThreadedComment,
  ThreadedCommentOptions,
  TableStyleDefinition,
  TableStyleElements,
  WorkbookProtection,
} from '../core/types';
import type { ExcelWriterOptions } from '../writer';

import { acceptOrDrop } from './model';
import type { WorkbookSheet } from './model';
import type { GridAxis, GridShift } from '../core/shift';
import { toBytes } from '../core/package-paths';
import { checkLines, copyRow, shiftLines } from './lines';
import type { CarriedPackage } from './carry';
import type { SourcedChart } from '../reader/charts';
import type { WorkbookParts } from './parts';

const setMember = (members: Set<number>, index: number, present: boolean): void => {
  if (present) members.add(index);
  else members.delete(index);
};

const resultOf = (cell: ParsedCell): FormulaResult | undefined => {
  switch (cell.type) {
    case 'empty':
      return undefined;
    case 'error':
      return isExcelErrorValue(cell.value) ? { error: cell.value } : undefined;
    default:
      return cell.value;
  }
};

const cellToValue = (cell: ParsedCell): CellValue => {
  if (cell.type === 'string' && cell.richText && cell.formula === undefined) {
    return { richText: cell.richText };
  }
  if (cell.formula !== undefined) {
    const result = resultOf(cell);
    return result === undefined ? { formula: cell.formula } : { formula: cell.formula, result };
  }
  if (cell.type === 'error' && isExcelErrorValue(cell.value)) return { error: cell.value };
  return cell.value;
};

const placeRows = (rows: ParsedCell[][]): CellValue[][] => {
  const data: CellValue[][] = [];
  rowIndexes(rows).forEach(index => {
    data[index] = rows[index].map(cellToValue);
  });
  return data;
};

const canonicalHyperlink = (link: Hyperlink): Hyperlink => ({
  ...link,
  range: prepareHyperlink(link).ref,
});

const canonicalAutoFilter = (autoFilter: AutoFilter): AutoFilter => ({
  range: formatRange(parseRange(autoFilter.range)),
});

const canonicalNote = (entry: Note): Note => note(entry.cell, entry.text, entry).note;

const canonicalTable = (entry: TableDefinition): TableDefinition => table(entry.range, entry).table;

const copyThreadedComment = (entry: ThreadedComment): ThreadedComment => ({
  ...entry,
  ...(entry.replies ? { replies: entry.replies.map(reply => ({ ...reply })) } : {}),
});

const copyPivotTable = (entry: PivotTableDefinition): PivotTableDefinition => ({
  ...entry,
  rows: [...entry.rows],
  columns: [...entry.columns],
  filters: [...entry.filters],
  values: entry.values.map(value => ({ ...value })),
});

const sourceSheetOf = (entry: PivotTableDefinition): string =>
  splitSheetReference(entry.source)?.sheet ?? '';

const copyTable = (entry: TableDefinition): TableDefinition => ({
  ...entry,
  ...(entry.totalsRow ? { totalsRow: { ...entry.totalsRow } } : {}),
  ...(entry.calculatedColumns ? { calculatedColumns: { ...entry.calculatedColumns } } : {}),
});

const isCustomStyle = (style: string | undefined): style is string =>
  style !== undefined && style !== 'none' && !isTableStyle(style);

const canonicalTableStyle = ({ name, elements }: TableStyleDefinition): TableStyleDefinition => {
  const part = tableStyle(name, elements);
  return { name: part.name, elements: part.elements };
};

const copyTableStyle = ({ name, elements }: TableStyleDefinition): TableStyleDefinition => ({
  name,
  elements: Object.fromEntries(
    Object.entries(elements).map(([type, element]) => [type, { ...element }])
  ),
});

const loadHyperlinks = (links: Hyperlink[] = []): Hyperlink[] => {
  const byRange = new Map<string, Hyperlink>();

  for (const link of links.flatMap(link => acceptOrDrop(link, canonicalHyperlink))) {
    if (byRange.size === EXCEL_LIMITS.MAX_HYPERLINKS) break;
    if (!byRange.has(link.range)) byRange.set(link.range, link);
  }

  return [...byRange.values()];
};

export interface WorkbookMetadata {
  creator?: string;
  title?: string;
  subject?: string;
}

type WorkbookReaderPart =
  | 'images'
  | 'charts'
  | 'notes'
  | 'tables'
  | 'pivotTables'
  | 'threadedComments'
  | 'protection'
  | 'formatExtensions';

export interface WorkbookLoadOptions
  extends Omit<ExcelReaderOptions, WorkbookReaderPart>, WorkbookParts {}

const MACRO_ENABLED_TYPE = 'application/vnd.ms-excel.sheet.macroEnabled.12';

const PART_KINDS: Array<[keyof WorkbookParts, string]> = [
  ['charts', 'workbookCharts'],
  ['pivotTables', 'workbookPivotTables'],
  ['threadedComments', 'workbookThreadedComments'],
  ['formatExtensions', 'workbookFormatExtensions'],
  ['unknownParts', 'workbookUnknownParts'],
];

const checkParts = (options: WorkbookParts | undefined): WorkbookParts => {
  const parts: Record<string, unknown> = {};
  for (const [option, kind] of PART_KINDS) {
    const value = options?.[option];
    if (value === undefined) continue;
    if ((value as { kind?: string } | null)?.kind !== kind) {
      throw invalidInput(`Create ${option} with ${kind}() from excel-bridge`);
    }
    parts[option] = value;
  }
  return parts as WorkbookParts;
};

const needsPart = (method: string, feature: string, option: string, helper: string) =>
  invalidInput(
    `${method} needs the ${feature} part: load or create the workbook with { ${option}: ${helper}() }`
  );

export class Workbook {
  private sheets: WorkbookSheet[] = [];
  private metadata: WorkbookMetadata = {};
  private definedNames: DefinedNameInput[] = [];
  private protection?: WorkbookProtection;
  private tableStyles: TableStyleDefinition[] = [];
  private carried?: CarriedPackage;

  private constructor(private readonly parts: WorkbookParts) {}

  static create(parts?: WorkbookParts): Workbook {
    return new Workbook(checkParts(parts));
  }

  static fromBuffer(buffer: Uint8Array | ArrayBuffer, options?: WorkbookLoadOptions): Workbook {
    const {
      charts,
      pivotTables,
      threadedComments,
      formatExtensions,
      unknownParts,
      ...readerOptions
    } = options ?? {};
    const parts = checkParts({
      charts,
      pivotTables,
      threadedComments,
      formatExtensions,
      unknownParts,
    });
    const bytes = toBytes(buffer);
    const reader = new ExcelReader({
      ...readerOptions,
      images: readImages(),
      charts: parts.charts?.reader,
      notes: readNotes(),
      tables: readTables(),
      pivotTables: parts.pivotTables?.reader,
      threadedComments: parts.threadedComments?.reader,
      protection: readProtection(),
      formatExtensions: parts.formatExtensions?.reader,
    });
    const workbook = Workbook.fromParsed(reader.parseFromBuffer(bytes), parts);
    workbook.carried = parts.unknownParts?.load(
      bytes,
      readerOptions,
      { charts: parts.charts !== undefined, rules: parts.formatExtensions?.modeledRules },
      workbook.sheets
    );
    return workbook;
  }

  static async fromFile(file: File, options?: WorkbookLoadOptions): Promise<Workbook> {
    return Workbook.fromBuffer(new Uint8Array(await file.arrayBuffer()), options);
  }

  get hasMacros(): boolean {
    return this.carried !== undefined && this.parts.unknownParts?.hasMacros(this.carried) === true;
  }

  private static fromParsed(parsed: ParsedWorkbook, parts: WorkbookParts): Workbook {
    const workbook = new Workbook(parts);
    const { threadedComments: threaded, formatExtensions } = parts;
    workbook.metadata = {
      creator: parsed.metadata.creator,
      title: parsed.metadata.title,
      subject: parsed.metadata.subject,
    };
    workbook.definedNames = (parsed.definedNames ?? []).map(name => ({ ...name }));
    workbook.tableStyles = (parsed.tableStyles ?? []).flatMap(style =>
      acceptOrDrop(style, canonicalTableStyle)
    );
    const styleNames = new Set(workbook.tableStyles.map(style => style.name.toLowerCase()));
    const knownStyle = (entry: TableDefinition): TableDefinition =>
      isCustomStyle(entry.style) && !styleNames.has(entry.style.toLowerCase())
        ? { ...entry, style: 'none' }
        : entry;
    workbook.protection = parsed.protection
      ? acceptOrDrop(parsed.protection, value => workbookProtection(value).protection)[0]
      : undefined;
    workbook.sheets = parsed.sheets.map(sheet => {
      const threadedComments = threaded
        ? (sheet.threadedComments ?? []).flatMap(entry =>
            acceptOrDrop(
              entry,
              value => threaded.threadedComment(value.cell, value).threadedComment
            )
          )
        : [];
      const threadedCells = new Set(threadedComments.map(entry => entry.cell));
      return {
        name: sheet.name,
        ...(sheet.state ? { state: sheet.state } : {}),
        data: placeRows(sheet.data),
        styles: sheet.styles ?? {},
        validations: sheet.validations.map(validation => ({ ...validation })),
        mergeCells: sheet.mergeCells ?? [],
        conditionalFormats: formatExtensions
          ? (sheet.conditionalFormats ?? []).flatMap(format =>
              acceptOrDrop(format, formatExtensions.writable)
            )
          : (sheet.conditionalFormats ?? []),
        hyperlinks: loadHyperlinks(sheet.hyperlinks),
        images: sheet.images ?? [],
        charts: parts.charts ? ((sheet.charts ?? []) as SourcedChart[]) : [],
        autoFilter: sheet.autoFilter
          ? acceptOrDrop(sheet.autoFilter, canonicalAutoFilter)[0]
          : undefined,
        freezePane: sheet.freezePane,
        columnWidths: sheet.columnWidths,
        rowHeights: sheet.rowHeights,
        hiddenRows: new Set(sheet.hiddenRows),
        hiddenColumns: new Set(sheet.hiddenColumns),
        ...(sheet.rowOutlineLevels ? { rowOutlineLevels: sheet.rowOutlineLevels } : {}),
        ...(sheet.columnOutlineLevels ? { columnOutlineLevels: sheet.columnOutlineLevels } : {}),
        ...(sheet.view ? { view: sheet.view } : {}),
        ...(sheet.pageSetup ? { pageSetup: sheet.pageSetup } : {}),
        notes: (sheet.notes ?? [])
          .filter(entry => !threadedCells.has(entry.cell))
          .flatMap(entry => acceptOrDrop(entry, canonicalNote)),
        tables: (sheet.tables ?? []).flatMap(entry =>
          acceptOrDrop(knownStyle(entry), canonicalTable)
        ),
        pivotTables: [],
        threadedComments,
        ...(sheet.protection
          ? {
              protection: acceptOrDrop(
                sheet.protection,
                value => sheetProtection(value).protection
              )[0],
            }
          : {}),
      };
    });
    parts.pivotTables?.load(
      workbook.sheets,
      parsed.sheets.map(sheet => sheet.pivotTables ?? [])
    );
    return workbook;
  }

  getSheetNames(): string[] {
    return this.sheets.map(sheet => sheet.name);
  }

  getMetadata(): WorkbookMetadata {
    return { ...this.metadata };
  }

  setMetadata(metadata: WorkbookMetadata): void {
    this.metadata = { ...this.metadata, ...metadata };
  }

  private findSheet(name: string): WorkbookSheet {
    const sheet = this.sheets.find(s => s.name === name);
    if (!sheet) {
      throw invalidInput(`Sheet "${name}" not found`);
    }
    return sheet;
  }

  addSheet(name: string, data: CellValue[][] = []): void {
    validateSheetName(name);
    if (this.sheets.some(s => s.name.toLowerCase() === name.toLowerCase())) {
      throw invalidInput(`Sheet "${name}" already exists`);
    }
    this.sheets.push({
      name,
      data,
      styles: {},
      validations: [],
      mergeCells: [],
      conditionalFormats: [],
      hyperlinks: [],
      images: [],
      charts: [],
      hiddenRows: new Set(),
      hiddenColumns: new Set(),
      notes: [],
      tables: [],
      pivotTables: [],
      threadedComments: [],
    });
  }

  renameSheet(from: string, to: string): void {
    const sheet = this.findSheet(from);
    validateSheetName(to);
    if (this.sheets.some(s => s !== sheet && s.name.toLowerCase() === to.toLowerCase())) {
      throw invalidInput(`Sheet "${to}" already exists`);
    }
    for (const definedName of this.definedNames) {
      if (definedName.sheet === sheet.name) definedName.sheet = to;
    }
    for (const each of this.sheets) {
      each.pivotTables = each.pivotTables.map(entry => {
        const source = splitSheetReference(entry.source);
        return source && isSameSheet(source.sheet, sheet.name)
          ? { ...entry, source: `${quoteSheetName(to)}!${source.range}` }
          : entry;
      });
    }
    if (this.carried) this.parts.unknownParts?.rename(this.carried, this.sheets, sheet.name, to);
    sheet.name = to;
  }

  removeSheet(name: string): void {
    const index = this.sheets.findIndex(s => s.name === name);
    if (index === -1) {
      throw invalidInput(`Sheet "${name}" not found`);
    }
    this.sheets.splice(index, 1);
    this.definedNames = this.definedNames.filter(definedName => definedName.sheet !== name);
    for (const each of this.sheets) {
      each.pivotTables = each.pivotTables.filter(entry => !isSameSheet(sourceSheetOf(entry), name));
    }
  }

  getSheetData(name: string): CellValue[][] {
    return this.findSheet(name).data;
  }

  getCellValue(sheetName: string, row: number, col: number): CellValue {
    return this.findSheet(sheetName).data[row]?.[col] ?? null;
  }

  setCellValue(sheetName: string, row: number, col: number, value: CellValue): void {
    validateRowIndex(row);
    validateColIndex(col);
    const sheet = this.findSheet(sheetName);
    if (!sheet.data[row]) sheet.data[row] = [];
    sheet.data[row][col] = value;
  }

  insertRows(sheetName: string, index: number, count: number = 1): void {
    this.shiftLines(sheetName, 'row', index, count, false);
  }

  deleteRows(sheetName: string, index: number, count: number = 1): void {
    this.shiftLines(sheetName, 'row', index, count, true);
  }

  insertColumns(sheetName: string, index: number, count: number = 1): void {
    this.shiftLines(sheetName, 'col', index, count, false);
  }

  deleteColumns(sheetName: string, index: number, count: number = 1): void {
    this.shiftLines(sheetName, 'col', index, count, true);
  }

  duplicateRow(sheetName: string, index: number, count: number = 1): void {
    const sheet = this.findSheet(sheetName);
    checkLines('row', index, count, 1);
    this.applyShift(sheet, {
      sheet: sheet.name,
      axis: 'row',
      index: index + 1,
      count,
      duplicate: true,
    });
    copyRow(sheet, index, count);
  }

  private applyShift(sheet: WorkbookSheet, shift: GridShift): void {
    this.definedNames = shiftLines(
      this.sheets,
      sheet,
      this.definedNames,
      shift,
      this.parts.charts?.shift
    );
    if (this.carried) this.parts.unknownParts?.shift(this.carried, this.sheets, sheet, shift);
  }

  private shiftLines(
    sheetName: string,
    axis: GridAxis,
    index: number,
    count: number,
    deleting: boolean
  ): void {
    const sheet = this.findSheet(sheetName);
    checkLines(axis, index, count);
    this.applyShift(sheet, {
      sheet: sheet.name,
      axis,
      index,
      count: deleting ? -count : count,
    });
  }

  getCellStyle(sheetName: string, row: number, col: number): CellStyle | undefined {
    return this.findSheet(sheetName).styles[`${row}-${col}`];
  }

  setCellStyle(sheetName: string, row: number, col: number, style: CellStyle): void {
    validateRowIndex(row);
    validateColIndex(col);
    this.findSheet(sheetName).styles[`${row}-${col}`] = style;
  }

  getSheetState(sheetName: string): SheetState {
    return this.findSheet(sheetName).state ?? 'visible';
  }

  setSheetState(sheetName: string, state: SheetState): void {
    const sheet = this.findSheet(sheetName);
    if (state === 'visible') {
      delete sheet.state;
    } else {
      sheet.state = state;
    }
  }

  setMergeCells(sheetName: string, ranges: string[]): void {
    this.findSheet(sheetName).mergeCells = ranges;
  }

  setFreezePane(sheetName: string, pane: { row?: number; col?: number }): void {
    this.findSheet(sheetName).freezePane = pane;
  }

  setColumnWidths(sheetName: string, widths: number[]): void {
    this.findSheet(sheetName).columnWidths = widths;
  }

  setRowHeight(sheetName: string, row: number, height: number | null): void {
    const sheet = this.findSheet(sheetName);
    if (height === null) {
      delete sheet.rowHeights?.[row];
    } else {
      prepareLayout({ rowHeights: { [row]: height } });
      (sheet.rowHeights ??= {})[row] = height;
    }
  }

  getRowHeight(sheetName: string, row: number): number | undefined {
    return this.findSheet(sheetName).rowHeights?.[row];
  }

  setRowHidden(sheetName: string, row: number, hidden: boolean = true): void {
    prepareLayout({ hiddenRows: [row] });
    setMember(this.findSheet(sheetName).hiddenRows, row, hidden);
  }

  isRowHidden(sheetName: string, row: number): boolean {
    return this.findSheet(sheetName).hiddenRows.has(row);
  }

  setColumnHidden(sheetName: string, col: number, hidden: boolean = true): void {
    prepareLayout({ hiddenColumns: [col] });
    setMember(this.findSheet(sheetName).hiddenColumns, col, hidden);
  }

  isColumnHidden(sheetName: string, col: number): boolean {
    return this.findSheet(sheetName).hiddenColumns.has(col);
  }

  setRowOutlineLevel(sheetName: string, row: number, level: number): void {
    prepareLayout({ rowOutlineLevels: { [row]: level } });
    const sheet = this.findSheet(sheetName);
    if (level === 0) delete sheet.rowOutlineLevels?.[row];
    else (sheet.rowOutlineLevels ??= {})[row] = level;
  }

  getRowOutlineLevel(sheetName: string, row: number): number {
    return this.findSheet(sheetName).rowOutlineLevels?.[row] ?? 0;
  }

  setColumnOutlineLevel(sheetName: string, col: number, level: number): void {
    prepareLayout({ columnOutlineLevels: { [col]: level } });
    const sheet = this.findSheet(sheetName);
    if (level === 0) delete sheet.columnOutlineLevels?.[col];
    else (sheet.columnOutlineLevels ??= {})[col] = level;
  }

  getColumnOutlineLevel(sheetName: string, col: number): number {
    return this.findSheet(sheetName).columnOutlineLevels?.[col] ?? 0;
  }

  getSheetView(sheetName: string): SheetView {
    return { ...this.findSheet(sheetName).view };
  }

  setSheetView(sheetName: string, view: SheetView): void {
    const sheet = this.findSheet(sheetName);
    sheet.view = sheetView({ ...sheet.view, ...view }).view;
  }

  getPageSetup(sheetName: string): PageSetup {
    return { ...this.findSheet(sheetName).pageSetup };
  }

  setPageSetup(sheetName: string, setup: PageSetup): void {
    const sheet = this.findSheet(sheetName);
    sheet.pageSetup = pageSetup({ ...sheet.pageSetup, ...setup }).setup;
  }

  getDefinedNames(): DefinedNameInput[] {
    return this.definedNames.map(definedName => ({ ...definedName }));
  }

  setDefinedName(definedName: DefinedNameInput): void {
    const sameScope = (other: DefinedNameInput) =>
      other.name.toLowerCase() === definedName.name.toLowerCase() &&
      other.sheet === definedName.sheet;
    const next = [...this.definedNames.filter(other => !sameScope(other)), { ...definedName }];
    definedNames(next).resolve(this.getSheetNames());
    this.definedNames = next;
  }

  removeDefinedName(name: string, sheet?: string): void {
    this.definedNames = this.definedNames.filter(
      definedName =>
        !(definedName.name.toLowerCase() === name.toLowerCase() && definedName.sheet === sheet)
    );
  }

  setAutoWidth(sheetName: string, enabled: boolean): void {
    this.findSheet(sheetName).autoWidth = enabled;
  }

  addValidation(sheetName: string, validation: CellValidation): void {
    this.findSheet(sheetName).validations.push(validation);
  }

  addConditionalFormat(sheetName: string, format: ConditionalFormat): void {
    this.findSheet(sheetName).conditionalFormats.push(format);
  }

  setAutoFilter(sheetName: string, autoFilter: AutoFilter): void {
    this.findSheet(sheetName).autoFilter = canonicalAutoFilter(autoFilter);
  }

  getAutoFilter(sheetName: string): AutoFilter | undefined {
    const autoFilter = this.findSheet(sheetName).autoFilter;
    return autoFilter ? { ...autoFilter } : undefined;
  }

  removeAutoFilter(sheetName: string): void {
    const sheet = this.findSheet(sheetName);
    if (sheet.autoFilter) {
      const { start, end } = parseRange(sheet.autoFilter.range);
      sheet.hiddenRows.forEach(row => {
        if (row > start.row && row <= end.row) sheet.hiddenRows.delete(row);
      });
    }
    delete sheet.autoFilter;
  }

  setHyperlink(sheetName: string, hyperlink: Hyperlink): void {
    const sheet = this.findSheet(sheetName);
    const stored = canonicalHyperlink(hyperlink);
    const index = sheet.hyperlinks.findIndex(link => link.range === stored.range);

    if (index === -1) {
      sheet.hyperlinks.push(stored);
    } else {
      sheet.hyperlinks[index] = stored;
    }
  }

  getHyperlinks(sheetName: string): Hyperlink[] {
    return this.findSheet(sheetName).hyperlinks.map(link => ({ ...link }));
  }

  removeHyperlink(sheetName: string, range: string): void {
    const sheet = this.findSheet(sheetName);
    const parsed = parseRange(range);
    const ref = formatRange(parsed);
    const index = sheet.hyperlinks.findIndex(link => link.range === ref);
    if (index === -1) return;

    sheet.hyperlinks.splice(index, 1);

    const anchor = `${parsed.start.row}-${parsed.start.col}`;
    const style = sheet.styles[anchor];
    if (!style) return;

    const remaining: CellStyle = { ...style };
    if (remaining.underline === true) delete remaining.underline;
    if (remaining.color?.toUpperCase() === HYPERLINK_STYLE.color) delete remaining.color;

    if (Object.keys(remaining).length > 0) {
      sheet.styles[anchor] = remaining;
    } else {
      delete sheet.styles[anchor];
    }
  }

  getNotes(sheetName: string): Note[] {
    return this.findSheet(sheetName).notes.map(entry => ({ ...entry }));
  }

  setNote(sheetName: string, cell: string, text: string, options?: NoteOptions): void {
    const sheet = this.findSheet(sheetName);
    const stored = note(cell, text, options).note;
    sheet.notes = [...sheet.notes.filter(entry => entry.cell !== stored.cell), stored];
  }

  removeNote(sheetName: string, cell: string): void {
    const sheet = this.findSheet(sheetName);
    const target = note(cell, '').note.cell;
    sheet.notes = sheet.notes.filter(entry => entry.cell !== target);
  }

  getTables(sheetName: string): TableDefinition[] {
    return this.findSheet(sheetName).tables.map(copyTable);
  }

  addTable(sheetName: string, range: string, options: TableOptions): void {
    const sheet = this.findSheet(sheetName);
    const stored = table(range, options).table;
    if (isOpenTableRange(stored.range)) {
      throw invalidInput(`addTable needs a range with an end row, such as A1:D10, not ${range}`);
    }
    const key = stored.name.toLowerCase();
    if (this.sheets.some(other => other.tables.some(entry => entry.name.toLowerCase() === key))) {
      throw invalidInput(`A table named "${stored.name}" already exists`);
    }
    sheet.tables.push(stored);
  }

  removeTable(sheetName: string, name: string): void {
    const sheet = this.findSheet(sheetName);
    sheet.tables = sheet.tables.filter(entry => entry.name.toLowerCase() !== name.toLowerCase());
  }

  getPivotTables(sheetName: string): PivotTableDefinition[] {
    return this.findSheet(sheetName).pivotTables.map(copyPivotTable);
  }

  addPivotTable(sheetName: string, options: PivotTableOptions): void {
    const pivotTables = this.parts.pivotTables;
    if (!pivotTables) {
      throw needsPart('addPivotTable', 'pivot tables', 'pivotTables', 'workbookPivotTables');
    }
    const sheet = this.findSheet(sheetName);
    const stored = pivotTables.pivotTable(options).pivotTable;
    const key = stored.name.toLowerCase();
    if (sheet.pivotTables.some(entry => entry.name.toLowerCase() === key)) {
      throw invalidInput(`Sheet "${sheet.name}" already has a pivot table named "${stored.name}"`);
    }
    sheet.pivotTables.push(stored);
  }

  removePivotTable(sheetName: string, name: string): void {
    const sheet = this.findSheet(sheetName);
    sheet.pivotTables = sheet.pivotTables.filter(
      entry => entry.name.toLowerCase() !== name.toLowerCase()
    );
  }

  getThreadedComments(sheetName: string): ThreadedComment[] {
    return this.findSheet(sheetName).threadedComments.map(copyThreadedComment);
  }

  setThreadedComment(sheetName: string, cell: string, options: ThreadedCommentOptions): void {
    const threaded = this.parts.threadedComments;
    if (!threaded) {
      throw needsPart(
        'setThreadedComment',
        'threaded comments',
        'threadedComments',
        'workbookThreadedComments'
      );
    }
    const sheet = this.findSheet(sheetName);
    const stored = threaded.threadedComment(cell, options).threadedComment;
    if (sheet.notes.some(entry => entry.cell === stored.cell)) {
      throw invalidInput(`Cell ${stored.cell} already has a note; remove it first`);
    }
    sheet.threadedComments = [
      ...sheet.threadedComments.filter(entry => entry.cell !== stored.cell),
      stored,
    ];
  }

  removeThreadedComment(sheetName: string, cell: string): void {
    const sheet = this.findSheet(sheetName);
    const target = formatRange(parseRange(cell));
    sheet.threadedComments = sheet.threadedComments.filter(entry => entry.cell !== target);
  }

  getTableStyles(): TableStyleDefinition[] {
    return this.tableStyles.map(copyTableStyle);
  }

  setTableStyle(name: string, elements: TableStyleElements): void {
    const stored = canonicalTableStyle({ name, elements });
    const key = name.toLowerCase();
    this.tableStyles = [
      ...this.tableStyles.filter(style => style.name.toLowerCase() !== key),
      stored,
    ];
  }

  removeTableStyle(name: string): void {
    const key = name.toLowerCase();
    for (const sheet of this.sheets) {
      const user = sheet.tables.find(entry => entry.style?.toLowerCase() === key);
      if (user) {
        throw invalidInput(
          `Table "${user.name}" uses table style "${name}": change its style first`
        );
      }
    }
    this.tableStyles = this.tableStyles.filter(style => style.name.toLowerCase() !== key);
  }

  getSheetProtection(sheetName: string): SheetProtection | undefined {
    const protection = this.findSheet(sheetName).protection;
    return protection ? { ...protection } : undefined;
  }

  setSheetProtection(sheetName: string, protection: SheetProtection | null): void {
    const sheet = this.findSheet(sheetName);
    if (protection === null) delete sheet.protection;
    else sheet.protection = sheetProtection(protection).protection;
  }

  getWorkbookProtection(): WorkbookProtection | undefined {
    return this.protection ? { ...this.protection } : undefined;
  }

  setWorkbookProtection(protection: WorkbookProtection | null): void {
    this.protection = protection === null ? undefined : workbookProtection(protection).protection;
  }

  private toExcelData() {
    const { charts, pivotTables, threadedComments, formatExtensions, unknownParts } = this.parts;
    return this.sheets.map(sheet => ({
      data: sheet.data,
      validations: sheet.validations,
      styles: sheet.styles,
      mergeCells: sheet.mergeCells,
      conditionalFormats: formatExtensions
        ? sheet.conditionalFormats.map(formatExtensions.writable)
        : sheet.conditionalFormats,
      hyperlinks: sheet.hyperlinks,
      ...(unknownParts?.keepsDrawing(sheet)
        ? { images: [], charts: [] }
        : {
            images: sheet.images.map(restoreImage),
            charts: charts ? sheet.charts.flatMap(charts.restore) : [],
          }),
      notes: sheet.notes.map(entry => note(entry.cell, entry.text, entry)),
      tables: sheet.tables.map(entry => table(entry.range, entry)),
      threadedComments: threadedComments
        ? sheet.threadedComments.map(entry => threadedComments.threadedComment(entry.cell, entry))
        : [],
      pivotTables: pivotTables ? sheet.pivotTables.map(entry => pivotTables.pivotTable(entry)) : [],
      options: {
        name: sheet.name,
        state: sheet.state,
        freezePane: sheet.freezePane,
        columnWidths: sheet.columnWidths,
        rowHeights: sheet.rowHeights,
        hiddenRows: [...sheet.hiddenRows],
        hiddenColumns: [...sheet.hiddenColumns],
        autoWidth: sheet.autoWidth,
        autoFilter: sheet.autoFilter,
        rowOutlineLevels: sheet.rowOutlineLevels,
        columnOutlineLevels: sheet.columnOutlineLevels,
        view: sheet.view && sheetView(sheet.view),
        pageSetup: sheet.pageSetup && pageSetup(sheet.pageSetup),
        protection: sheet.protection && sheetProtection(sheet.protection),
      },
    }));
  }

  private writer(options?: Partial<ExcelWriterOptions>): ExcelWriter {
    const extra = options?.tableStyles ?? [];
    const replaced = new Set(extra.map(style => style?.name?.toLowerCase()));
    const carried = this.carried;
    const unknownParts = this.parts.unknownParts;
    const transform = options?.transform;
    return new ExcelWriter({
      ...this.metadata,
      definedNames: definedNames(this.definedNames),
      protection: this.protection && workbookProtection(this.protection),
      ...options,
      tableStyles: [
        ...this.tableStyles
          .filter(style => !replaced.has(style.name.toLowerCase()))
          .map(style => tableStyle(style.name, style.elements)),
        ...extra,
      ],
      transform:
        carried && unknownParts
          ? parts => {
              unknownParts.apply(carried, this.sheets, parts);
              transform?.(parts);
            }
          : transform,
    });
  }

  toBuffer(options?: Partial<ExcelWriterOptions>): Uint8Array {
    return this.writer(options).createWorkbookBuffer(this.toExcelData());
  }

  toBlob(options?: Partial<ExcelWriterOptions>): Blob {
    const blob = this.writer(options).createWorkbook(this.toExcelData());
    return this.hasMacros ? blob.slice(0, blob.size, MACRO_ENABLED_TYPE) : blob;
  }
}
