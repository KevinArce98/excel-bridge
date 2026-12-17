import { invalidInput } from '../core/errors';
import { normalizeColor } from '../core/style-manager';
import { escapeXml } from '../core/xml-escape';
import {
  columnLetterToIndex,
  formatRange,
  indexToColumnLetter,
  parseRange,
  quoteSheetName,
} from '../core/cell-ref';
import { EXCEL_LIMITS } from '../core/date-utils';
import { DEFAULT_MARGINS, PAPER_SIZES, checkNumber } from '../core/sheet-setup';
import type { DefinedNamesPart, PageSetupPart, SheetViewPart } from '../core/parts';
import type { DefinedName } from '../core/xml-templates';
import type { DefinedNameInput, PageMargins, PageSetup, SheetView } from '../core/types';

export type { DefinedNamesPart, PageSetupPart, SheetViewPart } from '../core/parts';

const MAX_HEADER_FOOTER_LENGTH = 255;

const flag = (name: string, on: boolean | undefined, whenOn = '1'): string =>
  on ? ` ${name}="${whenOn}"` : '';

const sheetViewAttributes = (view: SheetView = {}): string => {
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

const generatePageXml = (setup: PageSetup): string => {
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

const printNames =
  (setup: PageSetup) =>
  (sheetName: string, sheetIndex: number): DefinedName[] => {
    const sheet = quoteSheetName(sheetName);
    const names: DefinedName[] = [];
    if (setup.printArea) {
      const ranges = setup.printArea
        .split(',')
        .map(range => `${sheet}!${formatRange(parseRange(range.trim()), true)}`);
      names.push({ name: '_xlnm.Print_Area', localSheetId: sheetIndex, value: ranges.join(',') });
    }
    const titles = [
      setup.printTitleColumns ? `${sheet}!${absoluteColumnSpan(setup.printTitleColumns)}` : '',
      setup.printTitleRows ? `${sheet}!${absoluteRowSpan(setup.printTitleRows)}` : '',
    ].filter(Boolean);
    if (titles.length > 0) {
      names.push({ name: '_xlnm.Print_Titles', localSheetId: sheetIndex, value: titles.join(',') });
    }
    return names;
  };

const NAME_PATTERN = /^[A-Za-z_\\][A-Za-z0-9_.\\?]*$/;
const CELL_REFERENCE_LIKE = /^(?:[A-Za-z]{1,3}\d+|[Rr]\d*[Cc]\d*|[RrCc])$/;
const MAX_NAME_LENGTH = 255;
const RESERVED_PREFIX = '_xlnm.';

const resolveDefinedNames = (
  names: readonly DefinedNameInput[],
  sheetNames: string[]
): DefinedName[] => {
  const seen = new Set<string>();

  return names.map(({ name, refersTo, sheet, hidden }) => {
    const valid =
      typeof name === 'string' &&
      name.length <= MAX_NAME_LENGTH &&
      NAME_PATTERN.test(name) &&
      !CELL_REFERENCE_LIKE.test(name) &&
      !name.toLowerCase().startsWith(RESERVED_PREFIX.toLowerCase());
    if (!valid) {
      throw invalidInput(
        `Invalid defined name "${String(name)}": start with a letter, _ or \\, use letters, digits, _ . \\ or ?, and do not look like a cell reference`
      );
    }

    const localSheetId = sheet === undefined ? undefined : sheetNames.indexOf(sheet);
    if (localSheetId === -1) {
      throw invalidInput(`Defined name "${name}" refers to sheet "${sheet}", which does not exist`);
    }

    const scopeKey = `${localSheetId ?? ''}|${name.toLowerCase()}`;
    if (seen.has(scopeKey)) throw invalidInput(`Defined name "${name}" is defined twice`);
    seen.add(scopeKey);

    const value = String(refersTo ?? '').replace(/^=/, '');
    if (!value) throw invalidInput(`Defined name "${name}" needs refersTo`);

    return {
      name,
      value,
      ...(localSheetId !== undefined ? { localSheetId } : {}),
      ...(hidden ? { hidden: true } : {}),
    };
  });
};

export const sheetView = (view: SheetView): SheetViewPart => {
  const copy = { ...view };
  return {
    kind: 'sheetView',
    view: copy,
    viewAttributes: sheetViewAttributes(copy),
    sheetPrXml: copy.tabColor ? `<tabColor rgb="${normalizeColor(copy.tabColor)}"/>` : '',
  };
};

export const pageSetup = (setup: PageSetup): PageSetupPart => {
  const copy = { ...setup, ...(setup.margins ? { margins: { ...setup.margins } } : {}) };
  const names = printNames(copy);
  names('Sheet1', 0);
  return {
    kind: 'pageSetup',
    setup: copy,
    sheetPrXml: fitsToPage(copy) ? '<pageSetUpPr fitToPage="1"/>' : '',
    pageXml: generatePageXml(copy),
    printNames: names,
  };
};

export const definedNames = (names: readonly DefinedNameInput[]): DefinedNamesPart => {
  const copy = names.map(name => ({ ...name }));
  const scopes = [...new Set(copy.flatMap(name => (name.sheet === undefined ? [] : [name.sheet])))];
  resolveDefinedNames(copy, scopes);
  return {
    kind: 'definedNames',
    names: copy,
    resolve: sheetNames => resolveDefinedNames(copy, sheetNames),
  };
};
