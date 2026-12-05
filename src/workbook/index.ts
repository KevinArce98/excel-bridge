import { invalidInput } from '../core/errors';
import { ExcelReader } from '../reader';
import type { ExcelReaderOptions, ParsedCell, ParsedWorkbook } from '../reader';
import { rowIndexes } from '../core/rows';
import { ExcelWriter } from '../writer';
import { parseRange, formatRange } from '../core/cell-ref';
import { EXCEL_LIMITS, validateColIndex, validateRowIndex } from '../core/date-utils';
import { validateSheetName } from '../core/sheet-name';
import { isExcelErrorValue } from '../core/cells';
import { prepareLayout } from '../core/sheet-layout';
import {
  generatePageXml,
  generateSheetPrXml,
  printDefinedNames,
  sheetViewAttributes,
} from '../core/sheet-setup';
import { userDefinedNames } from '../core/defined-names';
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
  PageSetup,
  SheetState,
  SheetView,
} from '../core/types';
import type { ExcelWriterOptions } from '../writer';

interface WorkbookSheet {
  name: string;
  state?: SheetState;
  data: CellValue[][];
  styles: Record<string, CellStyle>;
  validations: CellValidation[];
  mergeCells: string[];
  conditionalFormats: ConditionalFormat[];
  hyperlinks: Hyperlink[];
  autoFilter?: AutoFilter;
  freezePane?: { row?: number; col?: number };
  columnWidths?: number[];
  rowHeights?: Record<number, number>;
  hiddenRows: Set<number>;
  hiddenColumns: Set<number>;
  rowOutlineLevels?: Record<number, number>;
  columnOutlineLevels?: Record<number, number>;
  view?: SheetView;
  pageSetup?: PageSetup;
  autoWidth?: boolean;
}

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

const acceptOrDrop = <T>(value: T, canonicalize: (value: T) => T): T[] => {
  try {
    return [canonicalize(value)];
  } catch {
    return [];
  }
};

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

export class Workbook {
  private sheets: WorkbookSheet[] = [];
  private metadata: WorkbookMetadata = {};
  private definedNames: DefinedNameInput[] = [];

  private constructor() {}

  static create(): Workbook {
    return new Workbook();
  }

  static fromBuffer(buffer: Uint8Array | ArrayBuffer, options?: ExcelReaderOptions): Workbook {
    const reader = new ExcelReader(options);
    return Workbook.fromParsed(reader.parseFromBuffer(buffer));
  }

  static async fromFile(file: File, options?: ExcelReaderOptions): Promise<Workbook> {
    const reader = new ExcelReader(options);
    return Workbook.fromParsed(await reader.parseFromFile(file));
  }

  private static fromParsed(parsed: ParsedWorkbook): Workbook {
    const workbook = new Workbook();
    workbook.metadata = {
      creator: parsed.metadata.creator,
      title: parsed.metadata.title,
      subject: parsed.metadata.subject,
    };
    workbook.definedNames = (parsed.definedNames ?? []).map(name => ({ ...name }));
    workbook.sheets = parsed.sheets.map(sheet => {
      return {
        name: sheet.name,
        ...(sheet.state ? { state: sheet.state } : {}),
        data: placeRows(sheet.data),
        styles: sheet.styles ?? {},
        validations: sheet.validations.map(validation => ({ ...validation })),
        mergeCells: sheet.mergeCells ?? [],
        conditionalFormats: sheet.conditionalFormats ?? [],
        hyperlinks: loadHyperlinks(sheet.hyperlinks),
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
      };
    });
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
      hiddenRows: new Set(),
      hiddenColumns: new Set(),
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
    sheet.name = to;
  }

  removeSheet(name: string): void {
    const index = this.sheets.findIndex(s => s.name === name);
    if (index === -1) {
      throw invalidInput(`Sheet "${name}" not found`);
    }
    this.sheets.splice(index, 1);
    this.definedNames = this.definedNames.filter(definedName => definedName.sheet !== name);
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
    const merged = { ...sheet.view, ...view };
    sheetViewAttributes(merged);
    generateSheetPrXml(merged);
    sheet.view = merged;
  }

  getPageSetup(sheetName: string): PageSetup {
    return { ...this.findSheet(sheetName).pageSetup };
  }

  setPageSetup(sheetName: string, pageSetup: PageSetup): void {
    const sheet = this.findSheet(sheetName);
    const merged = { ...sheet.pageSetup, ...pageSetup };
    generatePageXml(merged);
    printDefinedNames([sheet.name], [merged]);
    sheet.pageSetup = merged;
  }

  getDefinedNames(): DefinedNameInput[] {
    return this.definedNames.map(definedName => ({ ...definedName }));
  }

  setDefinedName(definedName: DefinedNameInput): void {
    const sameScope = (other: DefinedNameInput) =>
      other.name.toLowerCase() === definedName.name.toLowerCase() &&
      other.sheet === definedName.sheet;
    const next = [...this.definedNames.filter(other => !sameScope(other)), { ...definedName }];
    userDefinedNames(next, this.getSheetNames());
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

  private toExcelData() {
    return this.sheets.map(sheet => ({
      data: sheet.data,
      validations: sheet.validations,
      styles: sheet.styles,
      mergeCells: sheet.mergeCells,
      conditionalFormats: sheet.conditionalFormats,
      hyperlinks: sheet.hyperlinks,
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
        view: sheet.view,
        pageSetup: sheet.pageSetup,
      },
    }));
  }

  toBuffer(options?: Partial<ExcelWriterOptions>): Uint8Array {
    const writer = new ExcelWriter({
      ...this.metadata,
      definedNames: this.definedNames,
      ...options,
    });
    return writer.createWorkbookBuffer(this.toExcelData());
  }

  toBlob(options?: Partial<ExcelWriterOptions>): Blob {
    const writer = new ExcelWriter({
      ...this.metadata,
      definedNames: this.definedNames,
      ...options,
    });
    return writer.createWorkbook(this.toExcelData());
  }
}
