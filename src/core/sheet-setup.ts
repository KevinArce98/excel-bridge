import { invalidInput } from './errors';
import { normalizeColor } from './style-manager';
import { escapeXml } from './xml-escape';
import {
  columnLetterToIndex,
  formatRange,
  indexToColumnLetter,
  parseRange,
  quoteSheetName,
} from './cell-ref';
import { EXCEL_LIMITS } from './date-utils';
import type { DefinedName } from './xml-templates';
import type { PageMargins, PageSetup, SheetView } from './types';

export const PAPER_SIZES = {
  letter: 1,
  tabloid: 3,
  legal: 5,
  a3: 8,
  a4: 9,
  a5: 11,
} as const;

export const MAX_OUTLINE_LEVEL = 7;

export const DEFAULT_MARGINS: Required<PageMargins> = {
  left: 0.7,
  right: 0.7,
  top: 0.75,
  bottom: 0.75,
  header: 0.3,
  footer: 0.3,
};

const MAX_HEADER_FOOTER_LENGTH = 255;

const checkNumber = (
  label: string,
  value: unknown,
  min: number,
  max: number,
  wholeNumber = true
): number => {
  const valid =
    typeof value === 'number' &&
    Number.isFinite(value) &&
    value >= min &&
    value <= max &&
    (!wholeNumber || Number.isInteger(value));
  if (!valid) {
    throw invalidInput(
      `${label} ${String(value)} must be ${wholeNumber ? 'a whole number' : 'a number'} from ${min} to ${max}`
    );
  }
  return value as number;
};

export const checkOutlineLevel = (label: string, level: unknown): number =>
  checkNumber(`${label} outline level`, level, 0, MAX_OUTLINE_LEVEL);

const flag = (name: string, on: boolean | undefined, whenOn = '1'): string =>
  on ? ` ${name}="${whenOn}"` : '';

export const sheetViewAttributes = (view: SheetView = {}): string => {
  let attributes = '';
  if (view.rightToLeft) attributes += ' rightToLeft="1"';
  if (view.showGridLines === false) attributes += ' showGridLines="0"';
  if (view.zoom !== undefined) {
    const zoom = checkNumber('Zoom', view.zoom, 10, 400);
    attributes += ` zoomScale="${zoom}" zoomScaleNormal="${zoom}"`;
  }
  return attributes;
};

const fitsToPage = (setup?: PageSetup): boolean =>
  setup?.fitToWidth !== undefined || setup?.fitToHeight !== undefined;

export const generateSheetPrXml = (view?: SheetView, setup?: PageSetup): string => {
  const tabColor = view?.tabColor ? `<tabColor rgb="${normalizeColor(view.tabColor)}"/>` : '';
  const pageSetUpPr = fitsToPage(setup) ? '<pageSetUpPr fitToPage="1"/>' : '';
  return tabColor || pageSetUpPr ? `\n  <sheetPr>${tabColor}${pageSetUpPr}</sheetPr>` : '';
};

const highestLevel = (levels: Record<number, number> = {}): number =>
  Object.values(levels).reduce((highest, level) => Math.max(highest, level), 0);

export const generateSheetFormatPrXml = (
  rowOutlineLevels?: Record<number, number>,
  columnOutlineLevels?: Record<number, number>
): string => {
  const rowLevel = highestLevel(rowOutlineLevels);
  const columnLevel = highestLevel(columnOutlineLevels);
  if (!rowLevel && !columnLevel) return '';
  return `\n  <sheetFormatPr defaultRowHeight="15"${rowLevel ? ` outlineLevelRow="${rowLevel}"` : ''}${columnLevel ? ` outlineLevelCol="${columnLevel}"` : ''}/>`;
};

const paperSizeCode = (paperSize: PageSetup['paperSize']): number | undefined => {
  if (paperSize === undefined) return undefined;
  if (typeof paperSize === 'number') return checkNumber('Paper size', paperSize, 1, 118);
  const code = PAPER_SIZES[paperSize];
  if (code === undefined) {
    throw invalidInput(
      `Unknown paper size "${String(paperSize)}": use ${Object.keys(PAPER_SIZES).join(', ')} or an Excel paper code`
    );
  }
  return code;
};

const headerFooterText = (label: string, text: string): string => {
  if (text.length > MAX_HEADER_FOOTER_LENGTH) {
    throw invalidInput(
      `${label} has ${text.length} characters, over Excel's limit of ${MAX_HEADER_FOOTER_LENGTH}`
    );
  }
  return escapeXml(text);
};

export const generatePageXml = (setup?: PageSetup): string => {
  if (!setup) return '';
  let xml = '';

  const printOptions =
    flag('horizontalCentered', setup.horizontalCentered) +
    flag('verticalCentered', setup.verticalCentered) +
    flag('gridLines', setup.printGridLines);
  if (printOptions) xml += `\n  <printOptions${printOptions}/>`;

  if (setup.margins) {
    const margins = { ...DEFAULT_MARGINS, ...setup.margins };
    const attributes = (Object.keys(DEFAULT_MARGINS) as (keyof PageMargins)[])
      .map(side => ` ${side}="${checkNumber(`Margin ${side}`, margins[side], 0, 49, false)}"`)
      .join('');
    xml += `\n  <pageMargins${attributes}/>`;
  }

  const paperSize = paperSizeCode(setup.paperSize);
  let pageSetup = paperSize !== undefined ? ` paperSize="${paperSize}"` : '';
  if (setup.scale !== undefined)
    pageSetup += ` scale="${checkNumber('Scale', setup.scale, 10, 400)}"`;
  if (setup.fitToWidth !== undefined) {
    pageSetup += ` fitToWidth="${checkNumber('fitToWidth', setup.fitToWidth, 0, 32767)}"`;
  }
  if (setup.fitToHeight !== undefined) {
    pageSetup += ` fitToHeight="${checkNumber('fitToHeight', setup.fitToHeight, 0, 32767)}"`;
  }
  if (setup.orientation !== undefined) {
    if (setup.orientation !== 'portrait' && setup.orientation !== 'landscape') {
      throw invalidInput(
        `Orientation "${String(setup.orientation)}" must be portrait or landscape`
      );
    }
    pageSetup += ` orientation="${setup.orientation}"`;
  }
  if (pageSetup) xml += `\n  <pageSetup${pageSetup}/>`;

  const header = setup.header
    ? `<oddHeader>${headerFooterText('Header', setup.header)}</oddHeader>`
    : '';
  const footer = setup.footer
    ? `<oddFooter>${headerFooterText('Footer', setup.footer)}</oddFooter>`
    : '';
  if (header || footer) xml += `\n  <headerFooter>${header}${footer}</headerFooter>`;

  return xml;
};

const ROW_SPAN = /^\$?([1-9]\d*):\$?([1-9]\d*)$/;
const COLUMN_SPAN = /^\$?([A-Z]{1,3}):\$?([A-Z]{1,3})$/i;

const absoluteRowSpan = (span: string): string => {
  const match = ROW_SPAN.exec(span.trim());
  if (!match) throw invalidInput(`Invalid row span "${span}": use a form such as 1:2`);
  const [first, last] = [Number(match[1]), Number(match[2])].sort((a, b) => a - b);
  if (last > EXCEL_LIMITS.MAX_ROWS) throw invalidInput(`Row span "${span}" is outside the sheet`);
  return `$${first}:$${last}`;
};

const absoluteColumnSpan = (span: string): string => {
  const match = COLUMN_SPAN.exec(span.trim());
  if (!match) throw invalidInput(`Invalid column span "${span}": use a form such as A:B`);
  const indexes = [match[1], match[2]].map(letters => columnLetterToIndex(letters.toUpperCase()));
  if (indexes.some(index => index >= EXCEL_LIMITS.MAX_COLS)) {
    throw invalidInput(`Column span "${span}" is outside the sheet`);
  }
  const [first, last] = indexes.sort((a, b) => a - b).map(indexToColumnLetter);
  return `$${first}:$${last}`;
};

export const printDefinedNames = (
  sheetNames: string[],
  setups: Array<PageSetup | undefined>
): DefinedName[] =>
  setups.flatMap((setup, index) => {
    if (!setup) return [];
    const sheet = quoteSheetName(sheetNames[index]);
    const names: DefinedName[] = [];
    if (setup.printArea) {
      const ranges = setup.printArea
        .split(',')
        .map(range => `${sheet}!${formatRange(parseRange(range.trim()), true)}`);
      names.push({ name: '_xlnm.Print_Area', localSheetId: index, value: ranges.join(',') });
    }
    const titles = [
      setup.printTitleColumns ? `${sheet}!${absoluteColumnSpan(setup.printTitleColumns)}` : '',
      setup.printTitleRows ? `${sheet}!${absoluteRowSpan(setup.printTitleRows)}` : '',
    ].filter(Boolean);
    if (titles.length > 0) {
      names.push({ name: '_xlnm.Print_Titles', localSheetId: index, value: titles.join(',') });
    }
    return names;
  });
