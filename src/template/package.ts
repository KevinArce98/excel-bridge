import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { ExcelBridgeError, invalidInput } from '../core/errors';
import { takeFromBudget } from '../core/zip-manager';
import type { PartBudget } from '../core/zip-manager';
import { relationshipIdOf, resolvePartPath, toBytes } from '../core/package-paths';
import { isDateNumFmtId } from '../core/date-utils';
import { parseXml } from '../reader/xml';
import type { XmlTree } from '../reader/xml';
import { attributeOf, rootPrefixOf } from './sheet-xml';

export interface TemplateOptions {
  maxPartBytes?: number;
  maxTotalBytes?: number;
}

export interface SheetPart {
  name: string;
  path: string;
}

const WORKBOOK_PATH = 'xl/workbook.xml';
const WORKBOOK_RELS_PATH = 'xl/_rels/workbook.xml.rels';
const CONTENT_TYPES_PATH = '[Content_Types].xml';
const CALC_PR_FOLLOWERS = [
  'oleSize',
  'customWorkbookViews',
  'pivotCaches',
  'smartTagPr',
  'smartTagTypes',
  'webPublishing',
  'fileRecoveryPr',
  'webPublishObjects',
  'extLst',
];

const toArray = <T>(value: T | T[] | undefined): T[] =>
  value === undefined || value === null ? [] : Array.isArray(value) ? value : [value];

const resolveLimits = (options?: TemplateOptions): PartBudget => {
  const budget: PartBudget = { maxPartBytes: 268_435_456, maxTotalBytes: 536_870_912, total: 0 };
  for (const name of ['maxPartBytes', 'maxTotalBytes'] as const) {
    const value = options?.[name];
    if (value === undefined) continue;
    if (!(typeof value === 'number' && value > 0)) {
      throw invalidInput(`${name} must be a number above 0, or Infinity`);
    }
    budget[name] = value;
  }
  return budget;
};

const parsePart = (path: string, xml: string): XmlTree => {
  try {
    return parseXml(xml);
  } catch (cause) {
    throw new ExcelBridgeError('INVALID_FILE', `${path}: ${(cause as Error).message}`, { cause });
  }
};

export const RELATIONSHIP =
  /<(?:[\w.-]+:)?Relationship\b[^>]*?(?:\/>|>[\s\S]*?<\/(?:[\w.-]+:)?Relationship>)/g;
const OVERRIDE = /<(?:[\w.-]+:)?Override\b[^>]*?(?:\/>|>[\s\S]*?<\/(?:[\w.-]+:)?Override>)/g;

const CHARACTER_ESCAPE = /_x([0-9A-Fa-f]{4})_/g;

const decodeEscapes = (text: string): string =>
  text.includes('_x')
    ? text.replace(CHARACTER_ESCAPE, (_, code: string) => String.fromCharCode(parseInt(code, 16)))
    : text;

const plainText = (node: unknown): string => {
  if (node == null) return '';
  if (typeof node === 'object') {
    const text = (node as XmlTree)['#text'];
    return text !== undefined ? String(text) : '';
  }
  return String(node);
};

export const decodedText = (node: unknown): string => decodeEscapes(plainText(node));

export const stringItemText = (item: unknown): string => {
  if (item == null) return '';
  if (typeof item !== 'object') return decodeEscapes(String(item));
  const tree = item as XmlTree;
  if (tree.t !== undefined) return decodedText(tree.t);
  if (tree.r !== undefined) {
    return decodeEscapes(
      toArray(tree.r)
        .map((run: XmlTree) => plainText(run?.t))
        .join('')
    );
  }
  return '';
};

export class TemplatePackage {
  private readonly entries: Record<string, Uint8Array>;
  private changed = false;
  readonly sheets: SheetPart[];
  readonly date1904: boolean;
  private dateStyles?: Set<number>;

  constructor(input: Uint8Array | ArrayBuffer, options?: TemplateOptions) {
    const bytes = toBytes(input);
    const budget = resolveLimits(options);
    try {
      this.entries = unzipSync(bytes, {
        filter: ({ name, originalSize }) => {
          takeFromBudget(budget, name, originalSize);
          return true;
        },
      });
    } catch (cause) {
      throw cause instanceof ExcelBridgeError
        ? cause
        : new ExcelBridgeError(
            'INVALID_FILE',
            'Invalid Excel file: Unable to extract ZIP contents',
            {
              cause,
            }
          );
    }
    const workbookXml = this.text(WORKBOOK_PATH);
    if (workbookXml === undefined) {
      throw new ExcelBridgeError('INVALID_FILE', 'Invalid Excel file structure');
    }
    const workbook = parsePart(WORKBOOK_PATH, workbookXml).workbook;
    const targets = this.workbookTargets();
    this.date1904 = ['1', 'true'].includes(String(workbook?.workbookPr?.date1904));
    this.sheets = toArray(workbook?.sheets?.sheet).map((element: XmlTree, index) => {
      const id = relationshipIdOf(element);
      const target = id !== undefined ? targets[id] : undefined;
      return {
        name: String(element.name ?? `Sheet${index + 1}`),
        path: target ?? `xl/worksheets/sheet${element.sheetId ?? index + 1}.xml`,
      };
    });
  }

  paths(): string[] {
    return Object.keys(this.entries);
  }

  text(path: string): string | undefined {
    const bytes = this.entries[path];
    return bytes ? strFromU8(bytes) : undefined;
  }

  replace(path: string, xml: string): void {
    this.entries[path] = strToU8(xml);
    this.changed = true;
  }

  sharedStrings(): string[] {
    const xml = this.text('xl/sharedStrings.xml');
    if (!xml) return [];
    return toArray(parsePart('xl/sharedStrings.xml', xml).sst?.si).map(stringItemText);
  }

  isDateStyle(style: string | undefined): boolean {
    if (!this.dateStyles) {
      this.dateStyles = new Set();
      const xml = this.text('xl/styles.xml');
      const styleSheet = xml ? parsePart('xl/styles.xml', xml).styleSheet : undefined;
      const customFormats: Record<number, string> = {};
      for (const format of toArray(styleSheet?.numFmts?.numFmt) as XmlTree[]) {
        customFormats[Number(format.numFmtId)] = String(format.formatCode);
      }
      toArray(styleSheet?.cellXfs?.xf).forEach((xf: XmlTree, index) => {
        if (isDateNumFmtId(Number(xf?.numFmtId ?? 0), customFormats)) this.dateStyles?.add(index);
      });
    }
    return this.dateStyles.has(Number(style ?? 0));
  }

  save(): Uint8Array {
    if (this.changed) {
      this.dropCalcChain();
      this.requestFullCalculation();
    }
    return zipSync(this.entries, { level: 6 });
  }

  private workbookTargets(): Record<string, string> {
    const targets: Record<string, string> = Object.create(null);
    const xml = this.text(WORKBOOK_RELS_PATH);
    if (!xml) return targets;
    for (const rel of toArray(parsePart(WORKBOOK_RELS_PATH, xml).Relationships?.Relationship)) {
      if (rel?.Id && rel.Target)
        targets[String(rel.Id)] = resolvePartPath('xl', String(rel.Target));
    }
    return targets;
  }

  private dropCalcChain(): void {
    let calcChainPath = 'xl/calcChain.xml';
    const relsXml = this.text(WORKBOOK_RELS_PATH);
    if (relsXml) {
      let removed = false;
      const kept = relsXml.replace(RELATIONSHIP, element => {
        if (!(attributeOf(element, 'Type') ?? '').endsWith('/calcChain')) return element;
        calcChainPath = resolvePartPath('xl', attributeOf(element, 'Target') ?? '');
        removed = true;
        return '';
      });
      if (removed) this.replace(WORKBOOK_RELS_PATH, kept);
    }
    if (!this.entries[calcChainPath]) return;
    delete this.entries[calcChainPath];
    const contentTypes = this.text(CONTENT_TYPES_PATH);
    if (!contentTypes) return;
    const partName = `/${calcChainPath}`;
    const kept = contentTypes.replace(OVERRIDE, element =>
      attributeOf(element, 'PartName') === partName ? '' : element
    );
    if (kept !== contentTypes) this.replace(CONTENT_TYPES_PATH, kept);
  }

  private requestFullCalculation(): void {
    const xml = this.text(WORKBOOK_PATH) as string;
    const prefix = rootPrefixOf(xml, WORKBOOK_PATH);
    const pattern = prefix.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const calcPr = new RegExp(`<${pattern}calcPr\\b[^>]*?/?>`).exec(xml);
    if (calcPr) {
      const tag = calcPr[0];
      if (attributeOf(tag, 'fullCalcOnLoad') === '1') return;
      const updated = /\sfullCalcOnLoad\s*=/.test(tag)
        ? tag.replace(/(\sfullCalcOnLoad\s*=\s*)(?:"[^"]*"|'[^']*')/, '$1"1"')
        : tag.replace(/^(<[^\s/>]+)/, '$1 fullCalcOnLoad="1"');
      this.replace(
        WORKBOOK_PATH,
        xml.slice(0, calcPr.index) + updated + xml.slice(calcPr.index + tag.length)
      );
      return;
    }
    const element = `<${prefix}calcPr fullCalcOnLoad="1"/>`;
    const follower = new RegExp(
      `<${pattern}(?:${CALC_PR_FOLLOWERS.join('|')})[\\s/>]|</${pattern}workbook\\s*>`
    ).exec(xml);
    if (!follower) throw new ExcelBridgeError('INVALID_FILE', `${WORKBOOK_PATH}: no </workbook>`);
    this.replace(WORKBOOK_PATH, xml.slice(0, follower.index) + element + xml.slice(follower.index));
  }
}
