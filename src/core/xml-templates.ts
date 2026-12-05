import { invalidInput } from './errors';
import { escapeXml, escapeXmlAttr } from './xml-escape';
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
import { isExcelErrorValue, splitCell } from './cells';
import { indexToColumnLetter, parseRange, formatRange, quoteSheetName } from './cell-ref';
import type { CellRange } from './cell-ref';
import { normalizeSqref } from './sqref';
import { RULE_OPERATORS, VALIDATION_TYPES, checkName } from './rule-names';
import { PreparedHyperlink, withHyperlinkStyles } from './hyperlinks';
import {
  AutoFilter,
  CellValue,
  CellValidation,
  CellStyle,
  ConditionalFormat,
  ConditionalFormatValue,
  FormulaResult,
  Hyperlink,
  SheetLayout,
  SheetState,
} from './types';
import { generateSheetFormatPrXml } from './sheet-setup';
import { checkPart, sheetPrXml } from './parts';
import type { PageSetupPart, SheetViewPart } from './parts';

export type { CellValidation, CellStyle } from './types';

export interface SheetGenerationOptions extends SheetLayout {
  autoWidth?: boolean;
  mergeCells?: string[];
  conditionalFormats?: ConditionalFormat[];
  sharedStrings?: Map<string, number>;
  autoFilter?: AutoFilter;
  hyperlinks?: Hyperlink[];
  view?: SheetViewPart;
  pageSetup?: PageSetupPart;
  drawingRelationshipId?: string;
}

export const generateDrawingXml = (relationshipId?: string): string =>
  relationshipId ? `\n  <drawing r:id="${relationshipId}"/>` : '';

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

const generateConditionalFormattingXml = (
  formats: ConditionalFormat[] = [],
  styleManager?: StyleManager
): string => {
  if (formats.length === 0) return '';

  return formats
    .map((cf, index) => {
      const priority = index + 1;
      const sqref = normalizeSqref(cf.range);

      if (cf.type === 'colorScale') {
        const cfvos =
          cf.colors.length === 3
            ? '<cfvo type="min"/><cfvo type="percentile" val="50"/><cfvo type="max"/>'
            : '<cfvo type="min"/><cfvo type="max"/>';
        const colorsXml = cf.colors
          .map(c => `<color rgb="${escapeXmlAttr(normalizeColor(c))}"/>`)
          .join('');
        return `\n  <conditionalFormatting sqref="${sqref}">\n    <cfRule type="colorScale" priority="${priority}">\n      <colorScale>${cfvos}${colorsXml}</colorScale>\n    </cfRule>\n  </conditionalFormatting>`;
      }

      const dxfId = styleManager ? styleManager.getDxfId(cf.style) : 0;

      if (cf.type === 'expression') {
        return `\n  <conditionalFormatting sqref="${sqref}">\n    <cfRule type="expression" dxfId="${dxfId}" priority="${priority}">\n      <formula>${escapeXml(cf.formula)}</formula>\n    </cfRule>\n  </conditionalFormatting>`;
      }

      const operator = checkName(RULE_OPERATORS, cf.operator, cf.range);
      const needsRange = cf.operator === 'between' || cf.operator === 'notBetween';
      if (needsRange && cf.value2 === undefined) {
        throw invalidInput(`Conditional format at ${cf.range} needs value2`);
      }
      const formulasXml = needsRange
        ? `<formula>${cfFormulaValue(cf.value)}</formula><formula>${cfFormulaValue(cf.value2 as ConditionalFormatValue)}</formula>`
        : `<formula>${cfFormulaValue(cf.value)}</formula>`;
      return `\n  <conditionalFormatting sqref="${sqref}">\n    <cfRule type="cellIs" dxfId="${dxfId}" priority="${priority}" operator="${operator}">${formulasXml}</cfRule>\n  </conditionalFormatting>`;
    })
    .join('');
};

const valueCellXml = (
  open: string,
  formulaXml: string,
  value: FormulaResult | null | undefined,
  ref: string,
  sharedStrings?: Map<string, number>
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
    if ('formula' in value || 'text' in value) {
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

  const space = stringValue !== stringValue.trim() ? ' xml:space="preserve"' : '';
  return `${open} t="inlineStr"><is><t${space}>${escapeCellText(stringValue)}</t></is></c>`;
};

export const generateRowXml = (
  row: CellValue[],
  rowIndex: number,
  styles: Record<string, CellStyle> = {},
  styleManager?: StyleManager,
  sharedStrings?: Map<string, number>,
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

export const drawingRelationshipIdFor = (links: PreparedHyperlink[]): string =>
  `rId${links.filter(link => link.rId !== undefined).length + 1}`;

export const generateHyperlinkRelsXml = (
  links: PreparedHyperlink[],
  drawing?: { target: string; type: string }
): string => {
  const relationships =
    links
      .map(link =>
        link.rId !== undefined && link.target !== undefined
          ? `\n  <Relationship Id="${link.rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${escapeXmlAttr(link.target)}" TargetMode="External"/>`
          : ''
      )
      .join('') +
    (drawing
      ? `\n  <Relationship Id="${drawingRelationshipIdFor(links)}" Type="${drawing.type}" Target="${drawing.target}"/>`
      : '');

  if (!relationships) return '';

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${XML_NS.main_rel}">${relationships}
</Relationships>`;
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
        usesRelationships: options.drawingRelationshipId !== undefined,
      }
    ) +
    rowsXml +
    generateWorksheetEnd(
      autoFilterXml,
      generateMergeCellsXml(options.mergeCells),
      generateConditionalFormattingXml(options.conditionalFormats, styleManager),
      generateDataValidationsXml(validations),
      generateHyperlinksXml(links),
      page?.pageXml,
      generateDrawingXml(options.drawingRelationshipId)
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

export const generateSharedStringsXml = (strings: string[]) => {
  const uniqueStrings = [...new Set(strings)];

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="${XML_NS.spreadsheetml}" count="${strings.length}" uniqueCount="${uniqueStrings.length}">
  ${uniqueStrings
    .map(str => {
      const space = str !== str.trim() ? ' xml:space="preserve"' : '';
      return `<si><t${space}>${escapeCellText(str)}</t></si>`;
    })
    .join('')}
</sst>`;
};

const stylesSection = (tag: string, count: number, body: string): string =>
  `  <${tag} count="${count}">\n${body}\n  </${tag}>\n`;

export const generateStylesXml = (styleManager = new StyleManager()) => {
  const numFmtsCount = styleManager.getNumFmtsCount();
  return `<?xml version="1.0"?>
<styleSheet xmlns="${XML_NS.spreadsheetml}">
${numFmtsCount > 0 ? stylesSection('numFmts', numFmtsCount, styleManager.generateNumFmtsXml()) : ''}${stylesSection('fonts', styleManager.getFontsCount(), styleManager.generateFontsXml())}${stylesSection('fills', styleManager.getFillsCount(), styleManager.generateFillsXml())}${stylesSection('borders', styleManager.getBordersCount(), styleManager.generateBordersXml())}  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
${stylesSection('cellXfs', styleManager.getCellXfsCount(), styleManager.generateCellXfsXml())}  <cellStyles count="1">
    <cellStyle name="Normal" xfId="0" builtinId="0"/>
  </cellStyles>
${stylesSection('dxfs', styleManager.getDxfsCount(), styleManager.generateDxfsXml())}  <tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>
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
  sheetStates: SheetState[] = []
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
  <workbookPr defaultThemeVersion="166925"/>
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

const LITERAL_ESCAPE_PREFIX = /_(?=x[0-9A-Fa-f]{4}_)/g;

const escapeCellText = (text: string): string =>
  escapeXml(text).replace(LITERAL_ESCAPE_PREFIX, '_x005F_').replace(/\r/g, '_x000D_');
