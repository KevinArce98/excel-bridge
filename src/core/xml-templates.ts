import { invalidInput } from './errors';
import { escapeCellText, escapeXml, escapeXmlAttr } from './xml-escape';
import { XML_NS } from './constants';
import { StyleManager, normalizeColor } from './style-manager';
import {
  dateToExcelSerial,
  isDate,
  validateRowIndex,
  validateColIndex,
  validateCellValue,
} from './date-utils';
import { calculateColumnWidths, generateColsXml } from './column-width';
import { rowIndexes } from './rows';
import { prepareLayout } from './sheet-layout';
import { isExcelErrorValue, isRichText, splitCell } from './cells';
import { indexToColumnLetter, parseRange, formatRange, quoteSheetName } from './cell-ref';
import type { CellRange } from './cell-ref';
import { normalizeSqref } from './sqref';
import {
  EXCEL_2010_OPTION,
  ICON_SET,
  RULE_OPERATORS,
  THRESHOLD_TYPE,
  VALIDATION_TYPES,
  checkName,
} from './rule-names';
import { PreparedHyperlink, withHyperlinkStyles } from './hyperlinks';
import type { PreparedAttachment } from './drawings';
import {
  AutoFilter,
  CellValue,
  CellValidation,
  CellStyle,
  ColorScaleConditionalFormat,
  ConditionalFormat,
  ConditionalFormatThreshold,
  DataBarConditionalFormat,
  IconSetConditionalFormat,
  ConditionalFormatValue,
  FormatExtensionSheet,
  FormulaResult,
  Hyperlink,
  RichTextCell,
  RichTextRun,
  SheetLayout,
  SheetState,
} from './types';
import { checkNumber, generateSheetFormatPrXml } from './sheet-setup';
import { checkPart, sheetPrXml } from './parts';
import type { PageSetupPart, SheetProtectionPart, SheetViewPart } from './parts';

export type { CellValidation, CellStyle } from './types';

export interface SheetGenerationOptions extends SheetLayout {
  autoWidth?: boolean;
  mergeCells?: string[];
  conditionalFormats?: ConditionalFormat[];
  sharedStrings?: Map<unknown, number>;
  autoFilter?: AutoFilter;
  hyperlinks?: Hyperlink[];
  view?: SheetViewPart;
  pageSetup?: PageSetupPart;
  protection?: SheetProtectionPart;
  attachmentXml?: string;
  counters?: FormatExtensionSheet['counters'];
}

export interface DefinedName {
  name: string;
  value: string;
  localSheetId?: number;
  hidden?: boolean;
}

const cfFormulaValue = (value: ConditionalFormatValue): string => {
  if (typeof value === 'number') return String(value);
  if (typeof value === 'string') return `&quot;${escapeXml(value.replace(/"/g, '""'))}&quot;`;
  return escapeXml(value.formula);
};

const DEFAULT_DATA_BAR_COLOR = '638EC6';

export const thresholdXml = (threshold: ConditionalFormatThreshold, range: string): string => {
  const { type, value } = threshold ?? ({} as Partial<ConditionalFormatThreshold>);
  if (!THRESHOLD_TYPE.test(String(type))) {
    throw invalidInput(`Unknown threshold type "${type}" at ${range}`);
  }
  if (type === 'min' || type === 'max') return `<cfvo type="${type}"/>`;
  const valid =
    typeof value === 'number' ? Number.isFinite(value) : typeof value === 'string' && value !== '';
  if (!valid) throw invalidInput(`Threshold "${type}" at ${range} needs a number or a formula`);
  return `<cfvo type="${type}" val="${escapeXmlAttr(String(value).replace(/^=/, ''))}"/>`;
};

export const showValueAttribute = (showValue?: boolean): string =>
  showValue === false ? ' showValue="0"' : '';

export const dataBarXml = (
  cf: DataBarConditionalFormat,
  min: ConditionalFormatThreshold,
  max: ConditionalFormatThreshold
): string =>
  `<dataBar${showValueAttribute(cf.showValue)}>${thresholdXml(min, cf.range)}${thresholdXml(max, cf.range)}<color rgb="${normalizeColor(cf.color ?? DEFAULT_DATA_BAR_COLOR)}"/></dataBar>`;

export const defaultThresholds = (count: number): ConditionalFormatThreshold[] =>
  Array.from({ length: count }, (_, index) => ({
    type: 'percent' as const,
    value: Math.round((index * 100) / count),
  }));

const checkExcel2007 = (cf: DataBarConditionalFormat | IconSetConditionalFormat): void => {
  const options = cf as unknown as Record<string, { type?: string } | undefined>;
  const names = [options.min?.type, options.max?.type, options.iconSet];
  for (const key in options) if (options[key] !== undefined) names.push(key);
  if (names.some(name => EXCEL_2010_OPTION.test(name as string))) {
    throw invalidInput(`Write the Excel 2010 options at ${cf.range} with ${cf.type}()`);
  }
};

const ruleBodyXml = (
  cf: ColorScaleConditionalFormat | DataBarConditionalFormat | IconSetConditionalFormat
): string => {
  if (cf.type === 'dataBar') {
    checkExcel2007(cf);
    return dataBarXml(
      cf,
      (cf.min ?? { type: 'min' }) as ConditionalFormatThreshold,
      (cf.max ?? { type: 'max' }) as ConditionalFormatThreshold
    );
  }
  if (cf.type === 'iconSet') {
    checkExcel2007(cf);
    if (!ICON_SET.test(cf.iconSet)) {
      throw invalidInput(`Unknown icon set "${cf.iconSet}" at ${cf.range}`);
    }
    const count = Number(cf.iconSet[0]);
    const thresholds = cf.thresholds ?? defaultThresholds(count);
    if (thresholds.length !== count) {
      throw invalidInput(`Icon set ${cf.iconSet} at ${cf.range} needs ${count} thresholds`);
    }
    return `<iconSet iconSet="${cf.iconSet}"${cf.reverse ? ' reverse="1"' : ''}${showValueAttribute(cf.showValue)}>${thresholds.map(threshold => thresholdXml(threshold, cf.range)).join('')}</iconSet>`;
  }
  return `<colorScale>${cf.colors.length === 3 ? '<cfvo type="min"/><cfvo type="percentile" val="50"/><cfvo type="max"/>' : '<cfvo type="min"/><cfvo type="max"/>'}${cf.colors.map(c => `<color rgb="${escapeXmlAttr(normalizeColor(c))}"/>`).join('')}</colorScale>`;
};

export const ruleXml = (sqref: string, rule: string): string =>
  `\n  <conditionalFormatting sqref="${sqref}">\n    ${rule}\n  </conditionalFormatting>`;

export const generateConditionalFormattingXml = (
  formats: ConditionalFormat[] = [],
  styleManager: StyleManager | undefined,
  extensions: FormatExtensionSheet
): string => {
  if (formats.length === 0) return '';

  return formats
    .map((cf, index) => {
      const priority = index + 1;
      const sqref = normalizeSqref(cf.range);

      if ((cf.type === 'dataBar' || cf.type === 'iconSet') && cf.extension) {
        return cf.extension.write(cf, priority, sqref, extensions);
      }

      if (cf.type === 'colorScale' || cf.type === 'dataBar' || cf.type === 'iconSet') {
        return ruleXml(
          sqref,
          `<cfRule type="${cf.type}" priority="${priority}">\n      ${ruleBodyXml(cf)}\n    </cfRule>`
        );
      }

      const dxfId = styleManager ? styleManager.getDxfId(cf.style) : 0;

      if (cf.type === 'expression') {
        return ruleXml(
          sqref,
          `<cfRule type="expression" dxfId="${dxfId}" priority="${priority}">\n      <formula>${escapeXml(cf.formula)}</formula>\n    </cfRule>`
        );
      }

      const operator = checkName(RULE_OPERATORS, cf.operator, cf.range);
      const needsRange = cf.operator === 'between' || cf.operator === 'notBetween';
      if (needsRange && cf.value2 === undefined) {
        throw invalidInput(`Conditional format at ${cf.range} needs value2`);
      }
      const formulasXml = needsRange
        ? `<formula>${cfFormulaValue(cf.value)}</formula><formula>${cfFormulaValue(cf.value2 as ConditionalFormatValue)}</formula>`
        : `<formula>${cfFormulaValue(cf.value)}</formula>`;
      return ruleXml(
        sqref,
        `<cfRule type="cellIs" dxfId="${dxfId}" priority="${priority}" operator="${operator}">${formulasXml}</cfRule>`
      );
    })
    .join('');
};

const runPropertiesXml = (run: RichTextRun): string => {
  const properties =
    (run.bold ? '<b/>' : '') +
    (run.italic ? '<i/>' : '') +
    (run.strike ? '<strike/>' : '') +
    (run.underline ? '<u/>' : '') +
    (run.fontSize === undefined
      ? ''
      : `<sz val="${checkNumber('Font size', run.fontSize, 1, 409, false)}"/>`) +
    (run.color ? `<color rgb="${normalizeColor(run.color)}"/>` : '') +
    (run.fontName ? `<rFont val="${escapeXmlAttr(run.fontName)}"/>` : '');
  return properties && `<rPr>${properties}</rPr>`;
};

const preserveSpace = (text: string): string =>
  text !== text.trim() ? ' xml:space="preserve"' : '';

export const richTextXml = (runs: RichTextRun[], ref: string): string => {
  if (!Array.isArray(runs) || runs.length === 0) {
    throw invalidInput(`Cell ${ref} needs at least one richText run`);
  }
  const xml = runs
    .map(run => {
      if (typeof run?.text !== 'string') {
        throw invalidInput(`Each richText run in cell ${ref} needs text`);
      }
      return `<r>${runPropertiesXml(run)}<t${preserveSpace(run.text)}>${escapeCellText(run.text)}</t></r>`;
    })
    .join('');
  validateCellValue(runs.map(run => run.text).join(''));
  return xml;
};

const valueCellXml = (
  open: string,
  formulaXml: string,
  value: FormulaResult | RichTextCell | null | undefined,
  ref: string,
  sharedStrings?: Map<unknown, number>
): string => {
  if (value === null || value === undefined) {
    return formulaXml ? `${open}>${formulaXml}</c>` : `${open}/>`;
  }

  if (value instanceof Date && !isDate(value)) {
    throw invalidInput(`Cell ${ref} holds an invalid Date`);
  }

  if (isDate(value)) {
    return `${open}>${formulaXml}<v>${dateToExcelSerial(value)}</v></c>`;
  }

  if (typeof value === 'number') {
    if (!Number.isFinite(value)) {
      throw invalidInput(`Cell ${ref} holds ${value}, which a worksheet cannot store`);
    }
    return `${open}>${formulaXml}<v>${value}</v></c>`;
  }

  if (typeof value === 'boolean') {
    return `${open} t="b">${formulaXml}<v>${value ? 1 : 0}</v></c>`;
  }

  if (typeof value === 'object') {
    if ('error' in value) {
      if (!isExcelErrorValue(value.error)) {
        throw invalidInput(`Cell ${ref} holds ${value.error}, which a worksheet cannot store`);
      }
      return `${open} t="e">${formulaXml}<v>${value.error}</v></c>`;
    }
    if (isRichText(value) && !formulaXml) {
      const runsXml = richTextXml(value.richText, ref);
      const index = sharedStrings?.get(value);
      return index === undefined
        ? `${open} t="inlineStr"><is>${runsXml}</is></c>`
        : `${open} t="s"><v>${index}</v></c>`;
    }
    if ('formula' in value || 'text' in value || 'richText' in value) {
      throw invalidInput(`Cell ${ref} needs a string formula or text`);
    }
  }

  const stringValue = value.toString();
  validateCellValue(stringValue);

  if (formulaXml) {
    return `${open} t="str">${formulaXml}<v>${escapeCellText(stringValue)}</v></c>`;
  }

  const index = sharedStrings?.get(stringValue);
  if (index !== undefined) {
    return `${open} t="s"><v>${index}</v></c>`;
  }

  return `${open} t="inlineStr"><is><t${preserveSpace(stringValue)}>${escapeCellText(stringValue)}</t></is></c>`;
};

export const generateRowXml = (
  row: CellValue[],
  rowIndex: number,
  styles: Record<string, CellStyle> = {},
  styleManager?: StyleManager,
  sharedStrings?: Map<unknown, number>,
  attributes: string = ''
): string => {
  validateRowIndex(rowIndex);
  let rowXml = `\n    <row r="${rowIndex + 1}"${attributes}>`;

  row.forEach((cellValue, colIndex) => {
    validateColIndex(colIndex);
    const ref = `${indexToColumnLetter(colIndex)}${rowIndex + 1}`;
    const cellStyle = styles[`${rowIndex}-${colIndex}`];
    if (typeof cellValue === 'number' && Number.isFinite(cellValue) && !cellStyle) {
      rowXml += `<c r="${ref}"><v>${cellValue}</v></c>`;
      return;
    }
    const { formula, value } = splitCell(cellValue);
    if (formula === '') {
      throw invalidInput(`Cell ${ref} needs a formula`);
    }
    const styleId = isDate(value)
      ? styleManager
        ? styleManager.getDateStyleId(cellStyle)
        : 0
      : cellStyle
        ? styleManager?.getStyleId(cellStyle)
        : undefined;
    const styleAttr = styleId === undefined ? '' : ` s="${styleId}"`;
    const formulaXml = formula === undefined ? '' : `<f>${escapeXml(formula)}</f>`;

    rowXml += valueCellXml(`<c r="${ref}"${styleAttr}`, formulaXml, value, ref, sharedStrings);
  });

  rowXml += `</row>`;
  return rowXml;
};

export const generateSheetViewsXml = (
  freezePane?: { row?: number; col?: number },
  viewAttributes = ''
): string => {
  if (!freezePane && !viewAttributes) return '';

  const { row = 0, col = 0 } = freezePane ?? {};
  validateRowIndex(row);
  validateColIndex(col);
  let sheetViewsXml = `  <sheetViews>
    <sheetView workbookViewId="0"${viewAttributes}>`;

  if (row > 0 || col > 0) {
    const topLeftCell = `${indexToColumnLetter(col)}${row + 1}`;
    let activePane = 'bottomRight';
    if (row > 0 && col === 0) {
      activePane = 'bottomLeft';
    } else if (col > 0 && row === 0) {
      activePane = 'topRight';
    }

    sheetViewsXml += `
      <pane`;
    if (col > 0) sheetViewsXml += ` xSplit="${col}"`;
    if (row > 0) sheetViewsXml += ` ySplit="${row}"`;
    sheetViewsXml += ` topLeftCell="${topLeftCell}" activePane="${activePane}" state="frozen"/>`;
  }

  sheetViewsXml += `
    </sheetView>
  </sheetViews>`;
  return sheetViewsXml;
};

const rangesOverlap = (a: CellRange, b: CellRange): boolean =>
  a.start.row <= b.end.row &&
  b.start.row <= a.end.row &&
  a.start.col <= b.end.col &&
  b.start.col <= a.end.col;

export const generateMergeCellsXml = (ranges: string[] = []): string => {
  if (ranges.length === 0) return '';

  const parsed = ranges.map(range => parseRange(range));
  parsed.forEach((range, index) => {
    for (let other = 0; other < index; other++) {
      if (rangesOverlap(range, parsed[other])) {
        throw invalidInput(`Merged ranges ${ranges[other]} and ${ranges[index]} overlap`);
      }
    }
  });

  let mergeCellsXml = `\n  <mergeCells count="${ranges.length}">`;
  parsed.forEach(range => {
    mergeCellsXml += `\n    <mergeCell ref="${formatRange(range)}"/>`;
  });
  return mergeCellsXml + `\n  </mergeCells>`;
};

export const generateAutoFilterXml = (autoFilter?: AutoFilter): string =>
  autoFilter ? `\n  <autoFilter ref="${formatRange(parseRange(autoFilter.range))}"/>` : '';

const optionalAttr = (name: string, value?: string): string =>
  value === undefined ? '' : ` ${name}="${escapeXmlAttr(value)}"`;

export const generateHyperlinksXml = (links: PreparedHyperlink[]): string => {
  if (links.length === 0) return '';

  const items = links
    .map(
      link =>
        `\n    <hyperlink ref="${link.ref}"${optionalAttr('r:id', link.rId)}${optionalAttr('location', link.location)}${optionalAttr('tooltip', link.tooltip)}${optionalAttr('display', link.display)}/>`
    )
    .join('');

  return `\n  <hyperlinks>${items}\n  </hyperlinks>`;
};

export const generateSheetRelationships = (
  links: PreparedHyperlink[],
  attachments: PreparedAttachment[] = []
): { xml: string; rels: string } => {
  let lastId = links.filter(link => link.rId !== undefined).length;
  let relationships = links
    .map(link =>
      link.rId !== undefined && link.target !== undefined
        ? `\n  <Relationship Id="${link.rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${escapeXmlAttr(link.target)}" TargetMode="External"/>`
        : ''
    )
    .join('');
  let xml = '';
  for (const attachment of attachments) {
    xml += attachment.sheetXml(
      attachment.relationships.map(([type, target]) => {
        const id = `rId${++lastId}`;
        relationships += `\n  <Relationship Id="${id}" Type="${type}" Target="${target}"/>`;
        return id;
      })
    );
  }

  return {
    xml,
    rels: relationships
      ? `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${XML_NS.main_rel}">${relationships}
</Relationships>`
      : '',
  };
};

export const sheetRelsPath = (sheetNumber: number): string =>
  `xl/worksheets/_rels/sheet${sheetNumber}.xml.rels`;

export interface WorksheetFrame {
  sheetPr?: string;
  sheetFormatPr?: string;
  usesRelationships?: boolean;
}

export const generateWorksheetStart = (
  sheetViews: string,
  cols: string,
  links: PreparedHyperlink[],
  { sheetPr = '', sheetFormatPr = '', usesRelationships = false }: WorksheetFrame = {}
): string => {
  const relationshipsNs =
    usesRelationships || links.some(link => link.rId !== undefined)
      ? ` xmlns:r="${XML_NS.relationships}"`
      : '';
  return `<?xml version="1.0"?>
<worksheet xmlns="${XML_NS.spreadsheetml}"${relationshipsNs}>${sheetPr}${sheetViews}${sheetFormatPr}${cols}
  <sheetData>`;
};

export const generateWorksheetEnd = (
  autoFilter: string,
  mergeCells: string,
  conditionalFormatting: string,
  dataValidations: string,
  hyperlinks: string,
  page = '',
  drawing = ''
): string => `
  </sheetData>${autoFilter}${mergeCells}${conditionalFormatting}${dataValidations}${hyperlinks}${page}${drawing}
</worksheet>`;

export const generatePreparedSheetXml = (
  data: CellValue[][],
  validations: CellValidation[],
  styles: Record<string, CellStyle>,
  styleManager: StyleManager | undefined,
  options: SheetGenerationOptions,
  links: PreparedHyperlink[]
): string => {
  const sheetStyles = withHyperlinkStyles(styles, links);
  const autoFilterXml = generateAutoFilterXml(options.autoFilter);

  const layout = prepareLayout(options);
  const populatedRows = rowIndexes(data);
  const layoutOnlyRows = layout.rows.filter(rowIndex => !(rowIndex in data));
  const rows =
    layoutOnlyRows.length === 0
      ? populatedRows
      : populatedRows.concat(layoutOnlyRows).sort((a, b) => a - b);

  let rowsXml = '';

  rows.forEach(rowIndex => {
    rowsXml += generateRowXml(
      data[rowIndex] ?? [],
      rowIndex,
      sheetStyles,
      styleManager,
      options.sharedStrings,
      layout.rowAttributes(rowIndex)
    );
  });

  const colsXml = generateColsXml(
    options.columnWidths ?? (options.autoWidth ? calculateColumnWidths(data) : []),
    layout
  );
  const view = checkPart<SheetViewPart>(options.view, 'sheetView');
  const page = checkPart<PageSetupPart>(options.pageSetup, 'pageSetup');
  const protection = checkPart<SheetProtectionPart>(options.protection, 'sheetProtection');
  const extensions: FormatExtensionSheet = {
    rules: '',
    counters: options.counters ?? { counts: {} },
  };
  const conditionalFormatting = generateConditionalFormattingXml(
    options.conditionalFormats,
    styleManager,
    extensions
  );

  return (
    generateWorksheetStart(
      generateSheetViewsXml(options.freezePane, view?.viewAttributes),
      colsXml,
      links,
      {
        sheetPr: sheetPrXml(view, page),
        sheetFormatPr: generateSheetFormatPrXml(
          options.rowOutlineLevels,
          options.columnOutlineLevels
        ),
        usesRelationships: !!options.attachmentXml,
      }
    ) +
    rowsXml +
    generateWorksheetEnd(
      (protection?.xml ?? '') + autoFilterXml,
      generateMergeCellsXml(options.mergeCells),
      conditionalFormatting,
      generateDataValidationsXml(validations),
      generateHyperlinksXml(links),
      page?.pageXml,
      (options.attachmentXml ?? '') + (extensions.list?.(extensions.rules) ?? '')
    )
  );
};

export const generateDataValidationsXml = (validations: CellValidation[] = []): string => {
  let validationsXml = '';
  if (validations.length > 0) {
    validationsXml = `
  <dataValidations count="${validations.length}">`;
    validations.forEach(v => {
      const type = checkName(VALIDATION_TYPES, v.type ?? 'list', v.range);
      const allowBlank = v.allowBlank === false ? '0' : '1';
      const sqref = normalizeSqref(v.range);

      if (type === 'list') {
        if (v.formula1 === undefined) {
          throw invalidInput(`Validation at ${v.range} needs formula1`);
        }
        validationsXml += `
    <dataValidation type="list" allowBlank="${allowBlank}" showInputMessage="1" showErrorMessage="1" sqref="${sqref}">
      <formula1>${escapeXml(v.formula1)}</formula1>
    </dataValidation>`;
        return;
      }

      const operator =
        type === 'custom'
          ? ''
          : ` operator="${checkName(RULE_OPERATORS, v.operator ?? 'between', v.range)}"`;
      let formulas = '';
      if (v.formula1 !== undefined) formulas += `<formula1>${escapeXml(v.formula1)}</formula1>`;
      if (v.formula2 !== undefined) formulas += `<formula2>${escapeXml(v.formula2)}</formula2>`;
      validationsXml += `
    <dataValidation type="${escapeXmlAttr(type)}"${operator} allowBlank="${allowBlank}" showInputMessage="1" showErrorMessage="1" sqref="${sqref}">${formulas}</dataValidation>`;
    });
    validationsXml += `
  </dataValidations>`;
  }

  return validationsXml;
};

export const generateSharedStringsXml = (strings: Array<string | RichTextCell>) => {
  const uniqueStrings = [...new Set(strings)];

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="${XML_NS.spreadsheetml}" count="${strings.length}" uniqueCount="${uniqueStrings.length}">
  ${uniqueStrings
    .map(item =>
      typeof item === 'string'
        ? `<si><t${preserveSpace(item)}>${escapeCellText(item)}</t></si>`
        : `<si>${richTextXml(item.richText, 'shared string')}</si>`
    )
    .join('')}
</sst>`;
};

const stylesSection = (tag: string, count: number, body: string): string =>
  `  <${tag} count="${count}">\n${body}\n  </${tag}>\n`;

export const generateStylesXml = (
  styleManager = new StyleManager(),
  tableStyles = '  <tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>'
) => {
  const numFmtsCount = styleManager.getNumFmtsCount();
  return `<?xml version="1.0"?>
<styleSheet xmlns="${XML_NS.spreadsheetml}">
${numFmtsCount > 0 ? stylesSection('numFmts', numFmtsCount, styleManager.generateNumFmtsXml()) : ''}${stylesSection('fonts', styleManager.getFontsCount(), styleManager.generateFontsXml())}${stylesSection('fills', styleManager.getFillsCount(), styleManager.generateFillsXml())}${stylesSection('borders', styleManager.getBordersCount(), styleManager.generateBordersXml())}  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
${stylesSection('cellXfs', styleManager.getCellXfsCount(), styleManager.generateCellXfsXml())}  <cellStyles count="1">
    <cellStyle name="Normal" xfId="0" builtinId="0"/>
  </cellStyles>
${stylesSection('dxfs', styleManager.getDxfsCount(), styleManager.generateDxfsXml())}${tableStyles}
</styleSheet>`;
};

export const generateContentTypesXml = (
  sheetCount: number = 1,
  hasSharedStrings: boolean = false,
  extraTypes: string = ''
) => {
  const sharedStringsOverride = hasSharedStrings
    ? '\n  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>'
    : '';

  const worksheetOverrides = Array.from({ length: sheetCount }, (_, i) => {
    const sheetNum = i + 1;
    return `  <Override PartName="/xl/worksheets/sheet${sheetNum}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`;
  }).join('\n');

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="${XML_NS.content_types}">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
${worksheetOverrides}${sharedStringsOverride}
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>${extraTypes}
</Types>`;
};

export const filterDatabaseNames = (
  sheetNames: string[],
  autoFilters: Array<AutoFilter | undefined>
): DefinedName[] =>
  autoFilters.flatMap((autoFilter, index) =>
    autoFilter
      ? [
          {
            name: '_xlnm._FilterDatabase',
            localSheetId: index,
            hidden: true,
            value: `${quoteSheetName(sheetNames[index])}!${formatRange(parseRange(autoFilter.range), true)}`,
          },
        ]
      : []
  );

const generateDefinedNamesXml = (definedNames: DefinedName[]): string => {
  if (definedNames.length === 0) return '';

  const items = definedNames
    .map(definedName => {
      const localSheetId =
        definedName.localSheetId !== undefined ? ` localSheetId="${definedName.localSheetId}"` : '';
      const hidden = definedName.hidden ? ' hidden="1"' : '';
      return `\n    <definedName name="${escapeXmlAttr(definedName.name)}"${localSheetId}${hidden}>${escapeXml(definedName.value)}</definedName>`;
    })
    .join('');

  return `\n  <definedNames>${items}\n  </definedNames>`;
};

export const generateWorkbookXml = (
  sheetNames: string[] = ['Sheet1'],
  definedNames: DefinedName[] = [],
  sheetStates: SheetState[] = [],
  protectionXml = ''
) => {
  const sheetsXml = sheetNames
    .map((name, index) => {
      const sheetId = index + 1;
      const rId = `rId${sheetId}`;
      const state = sheetStates[index] ?? 'visible';
      const stateAttribute = state === 'visible' ? '' : ` state="${escapeXmlAttr(state)}"`;
      return `    <sheet name="${escapeXmlAttr(name)}" sheetId="${sheetId}"${stateAttribute} r:id="${rId}"/>`;
    })
    .join('\n');
  const firstVisible = sheetNames.findIndex(
    (_, index) => (sheetStates[index] ?? 'visible') === 'visible'
  );
  const activeTab = firstVisible > 0 ? ` activeTab="${firstVisible}"` : '';

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="${XML_NS.spreadsheetml}" xmlns:r="${XML_NS.relationships}">
  <fileVersion appName="xl" lastEdited="7" lowestEdited="7" rupBuild="16925"/>
  <workbookPr defaultThemeVersion="166925"/>${protectionXml}
  <bookViews>
    <workbookView xWindow="0" yWindow="0" windowWidth="22260" windowHeight="12645"${activeTab}/>
  </bookViews>
  <sheets>
${sheetsXml}
  </sheets>${generateDefinedNamesXml(definedNames)}
  <calcPr calcId="162913" fullCalcOnLoad="1"/>
</workbook>`;
};

export const generateWorkbookRelsXml = (
  sheetCount: number = 1,
  hasSharedStrings: boolean = false
) => {
  const worksheetRels = Array.from({ length: sheetCount }, (_, i) => {
    const rId = i + 1;
    return `  <Relationship Id="rId${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${rId}.xml"/>`;
  }).join('\n');

  const stylesRId = sheetCount + 1;
  const sharedStringsRId = sheetCount + 2;

  return `<?xml version="1.0"?>
<Relationships xmlns="${XML_NS.main_rel}">
${worksheetRels}
  <Relationship Id="rId${stylesRId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>${hasSharedStrings ? `\n  <Relationship Id="rId${sharedStringsRId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>` : ''}
</Relationships>`;
};

export const generateCorePropsXml = (
  creator: string = 'Excel Bridge',
  title?: string,
  subject?: string
) => {
  const now = new Date().toISOString();
  const titleXml = title ? `\n  <dc:title>${escapeXml(title)}</dc:title>` : '';
  const subjectXml = subject ? `\n  <dc:subject>${escapeXml(subject)}</dc:subject>` : '';
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:creator>${escapeXml(creator)}</dc:creator>
  <cp:lastModifiedBy>${escapeXml(creator)}</cp:lastModifiedBy>
  <dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified>${titleXml}${subjectXml}
</cp:coreProperties>`;
};

export const generateAppPropsXml = () => {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">
  <Application>Excel Bridge</Application>
  <AppVersion>1.0</AppVersion>
</Properties>`;
};

export const generateRootRelsXml = () => {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${XML_NS.main_rel}">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>`;
};
