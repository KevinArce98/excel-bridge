import { strFromU8 } from 'fflate';
import { extractBinaryParts } from '../core/zip-manager';
import { resolveLimits } from '../core/reader-limits';
import type { ReaderLimitOptions } from '../core/reader-limits';
import { readTag } from '../template/sheet-xml';
import { CONDITIONAL_FORMATTINGS_URI } from '../core/excel2010';
import { colorResolver } from '../reader/colors';
import type { ColorResolver } from '../reader/colors';
import { parseXml } from '../reader/xml';
import {
  attribute,
  childElements,
  innerChildren,
  namespacesOf,
  parseRelationships,
  prefixOf,
  relationshipIdsIn,
  relationshipsPath,
  rootChildren,
  rootTagOf,
} from './carry-xml';
import type { PackageRelationship, XmlElement } from './carry-xml';
import type { CarryModel, ModeledRules } from './parts';

export interface CarriedPivotTable {
  rel: PackageRelationship;
  name: string;
  cacheId: string;
  dropped: boolean;
}

export interface CarriedPivotCache {
  cacheId: string;
  rel: PackageRelationship;
  dropped: boolean;
}

export interface CarriedSheet {
  sheetId: string;
  namespaces: Map<string, string>;
  codeName?: string;
  rels: PackageRelationship[];
  drawing?: PackageRelationship;
  pivotTables: CarriedPivotTable[];
  extPrefix: string;
  exts: string[];
}

export interface CarriedPackage {
  parts: Map<string, Uint8Array | string>;
  relationships: Map<string, PackageRelationship[]>;
  defaults: Map<string, string>;
  overrides: Map<string, string>;
  packageRels: PackageRelationship[];
  workbookRels: PackageRelationship[];
  extRels: PackageRelationship[];
  externalLinks: PackageRelationship[];
  pivotCaches: CarriedPivotCache[];
  workbookNamespaces: Map<string, string>;
  workbookExtPrefix: string;
  workbookExts: string[];
  workbookCodeName?: string;
  tableNames: Map<string, string>;
  sheets: Map<string, CarriedSheet>;
}

const WORKBOOK_PATH = 'xl/workbook.xml';
const ROOT_REGENERATED = new Set([
  'officeDocument',
  'core-properties',
  'extended-properties',
  'origin',
]);
const WORKBOOK_DROPPED = new Set([
  'worksheet',
  'chartsheet',
  'dialogsheet',
  'xlMacrosheet',
  'xlIntlMacrosheet',
  'styles',
  'sharedStrings',
  'calcChain',
  'sheetMetadata',
  'volatileDependencies',
  'revisionHeaders',
  'usernames',
  'person',
]);
const NEEDS_ELEMENT = new Set([
  'pivotCacheDefinition',
  'externalLink',
  'slicerCache',
  'timelineCache',
]);
const CELL_BOUND = /^(?:rd|richValue|richStyles)/;
const SHEET_IMPLICIT = new Set(['pivotTable', 'queryTable']);
const ANCHOR_OBJECTS = new Set(['pic', 'graphicFrame']);
const MODELED_ANCHOR_PARTS = new Set(['from', 'to', 'ext', 'clientData', ...ANCHOR_OBJECTS]);
const CONDITIONAL_FORMATTING =
  /<((?:[\w.-]+:)?)conditionalFormatting(?=[\s>])[\s\S]*?<\/\1conditionalFormatting\s*>/g;
const CF_RULE = (prefix: string) =>
  new RegExp(`<${prefix}cfRule(?=[\\s/>])[^>]*?(?:\\/>|>[\\s\\S]*?<\\/${prefix}cfRule\\s*>)`, 'g');
const LINKED_RULE_ID = /<(?:[\w.-]+:)?id>\s*([^<\s]+)\s*<\//g;
const CONTENT_TYPE = /<(?:[\w.-]+:)?(Default|Override)\b[^>]*>/g;
const ELEMENT_TAG = (name: string) => new RegExp(`<(?:[\\w.-]+:)?${name}(?=[\\s/>])[^>]*>`, 'g');

const SHEET_DATA = 'sheetData';
const LESS_THAN = 0x3c;
const SLASH = 0x2f;
const GREATER_THAN = 0x3e;

const matchesAt = (bytes: Uint8Array, at: number): boolean => {
  for (let offset = 0; offset < SHEET_DATA.length; offset++) {
    if (bytes[at + offset] !== SHEET_DATA.charCodeAt(offset)) return false;
  }
  return true;
};

const findSheetData = (bytes: Uint8Array, backwards: boolean): number => {
  const last = bytes.length - SHEET_DATA.length;
  for (let at = backwards ? last : 0; backwards ? at >= 0 : at <= last; at += backwards ? -1 : 1) {
    if (matchesAt(bytes, at)) return at;
  }
  return -1;
};

const tagStartBefore = (bytes: Uint8Array, at: number): number => {
  let start = at;
  while (start > 0 && bytes[start] !== LESS_THAN) start--;
  return start;
};

const withoutCells = (bytes: Uint8Array): string => {
  const first = findSheetData(bytes, false);
  const last = findSheetData(bytes, true);
  const open = tagStartBefore(bytes, first);
  const close = tagStartBefore(bytes, last);
  const prefix = strFromU8(bytes.subarray(open + 1, first));
  const end = bytes.indexOf(GREATER_THAN, last);
  const closes =
    first >= 0 &&
    last > first &&
    bytes[close + 1] === SLASH &&
    strFromU8(bytes.subarray(close + 2, last)) === prefix &&
    end > last;
  if (!closes) return strFromU8(bytes);
  return `${strFromU8(bytes.subarray(0, open))}<${prefix}sheetData/>${strFromU8(bytes.subarray(end + 1))}`;
};

const sheetDataEnd = (xml: string, prefix: string, path: string): number => {
  const start = xml.indexOf(`<${prefix}sheetData`);
  if (start < 0) return -1;
  const open = readTag(xml, start, path);
  if (!open || open.selfClosing) return open ? open.end : -1;
  const close = xml.indexOf(`</${prefix}sheetData`, open.end);
  return close < 0 ? -1 : (readTag(xml, close, path)?.end ?? -1);
};

const isModeledAnchor = (
  xml: string,
  element: XmlElement,
  path: string,
  charts: Set<string>,
  namespaces: Map<string, string>
): boolean => {
  if (element.local !== 'twoCellAnchor' && element.local !== 'oneCellAnchor') return false;
  const parts = innerChildren(xml, element, path);
  const objects = parts.filter(part => ANCHOR_OBJECTS.has(part.local));
  if (objects.length !== 1 || !parts.every(part => MODELED_ANCHOR_PARTS.has(part.local))) {
    return false;
  }
  const object = xml.slice(objects[0].start, objects[0].end);
  if (objects[0].local === 'pic') return /:embed\s*=/.test(object);
  const ids = relationshipIdsIn(object, namespaces);
  return ids.length === 1 && charts.has(ids[0]);
};

const holdsUnmodeledContent = (
  xml: string | undefined,
  path: string,
  charts: Set<string>
): boolean => {
  if (!xml) return false;
  const namespaces = namespacesOf(rootTagOf(xml, path));
  return rootChildren(xml, path).some(
    element => !isModeledAnchor(xml, element, path, charts, namespaces)
  );
};

const escapePrefix = (prefix: string): string => prefix.replace(/\./g, '\\.');

const withoutModeledRules = (
  ext: string,
  linked: Set<string>,
  color: () => ColorResolver,
  modeledRules: ModeledRules | undefined
): string | undefined => {
  let kept = 0;
  const filtered = ext.replace(CONDITIONAL_FORMATTING, (element, prefix: string) => {
    const modeled = modeledRules
      ? modeledRules(parseXml(`<r>${element}</r>`).r?.['x14:conditionalFormatting'], color())
      : [];
    let position = 0;
    let remaining = 0;
    const rules = element.replace(CF_RULE(escapePrefix(prefix)), rule => {
      const id = attribute(rule.slice(0, rule.indexOf('>') + 1), 'id');
      const isModeled = modeled[position++];
      if (isModeled || (id !== undefined && linked.has(id))) return '';
      remaining++;
      return rule;
    });
    if (position > 0 && remaining === 0) return '';
    kept++;
    return rules;
  });
  return kept > 0 ? filtered : undefined;
};

export const loadCarriedPackage = (
  bytes: Uint8Array,
  options: ReaderLimitOptions | null | undefined,
  model: CarryModel
): CarriedPackage => {
  const limits = resolveLimits(options);
  const files = extractBinaryParts(bytes, path => !path.endsWith('/'), {
    maxPartBytes: limits.maxPartBytes,
    maxTotalBytes: limits.maxTotalBytes,
    total: 0,
  });
  const text = (path: string): string | undefined =>
    files[path] ? strFromU8(files[path]) : undefined;
  let resolver: ColorResolver | undefined;
  const color = (): ColorResolver => {
    const styles = text('xl/styles.xml');
    resolver ??= colorResolver(
      styles ? parseXml(styles).styleSheet : undefined,
      text('xl/theme/theme1.xml')
    );
    return resolver;
  };
  const exists = (relationship: PackageRelationship): boolean =>
    !relationship.external && files[relationship.path] !== undefined;

  const pkg: CarriedPackage = {
    parts: new Map(),
    relationships: new Map(),
    defaults: new Map(),
    overrides: new Map(),
    packageRels: [],
    workbookRels: [],
    extRels: [],
    externalLinks: [],
    pivotCaches: [],
    workbookNamespaces: new Map(),
    workbookExtPrefix: '',
    workbookExts: [],
    tableNames: new Map(),
    sheets: new Map(),
  };

  for (const match of (text('[Content_Types].xml') ?? '').matchAll(CONTENT_TYPE)) {
    const contentType = attribute(match[0], 'ContentType');
    if (contentType === undefined) continue;
    if (match[1] === 'Default') {
      const extension = attribute(match[0], 'Extension');
      if (extension !== undefined) pkg.defaults.set(extension.toLowerCase(), contentType);
    } else {
      const partName = attribute(match[0], 'PartName');
      if (partName !== undefined) pkg.overrides.set(partName.replace(/^\//, ''), contentType);
    }
  }

  pkg.packageRels = parseRelationships(text('_rels/.rels'), '').filter(
    relationship => exists(relationship) && !ROOT_REGENERATED.has(relationship.kind)
  );

  const workbookXml = text(WORKBOOK_PATH) ?? '';
  const workbookRels = parseRelationships(text(relationshipsPath(WORKBOOK_PATH)), WORKBOOK_PATH);
  const workbookRel = new Map(workbookRels.map(relationship => [relationship.id, relationship]));
  pkg.workbookNamespaces = namespacesOf(rootTagOf(workbookXml, WORKBOOK_PATH));
  const referenced = new Set<string>();
  const sheetElements: string[] = [];

  for (const element of rootChildren(workbookXml, WORKBOOK_PATH)) {
    const body = workbookXml.slice(element.start, element.end);
    const relIds = (tag: string) => relationshipIdsIn(tag, pkg.workbookNamespaces);
    switch (element.local) {
      case 'sheets':
        for (const [tag] of body.matchAll(ELEMENT_TAG('sheet'))) {
          sheetElements.push(tag);
          relIds(tag).forEach(id => referenced.add(id));
        }
        break;
      case 'workbookPr':
        pkg.workbookCodeName = attribute(body, 'codeName');
        break;
      case 'pivotCaches':
        for (const [tag] of body.matchAll(ELEMENT_TAG('pivotCache'))) {
          const cacheId = attribute(tag, 'cacheId');
          const rel = workbookRel.get(relIds(tag)[0] ?? '');
          if (cacheId !== undefined && rel && exists(rel)) {
            pkg.pivotCaches.push({ cacheId, rel, dropped: false });
          }
        }
        break;
      case 'externalReferences': {
        const links = [...body.matchAll(ELEMENT_TAG('externalReference'))].map(([tag]) =>
          workbookRel.get(relIds(tag)[0] ?? '')
        );
        if (links.every(link => link && exists(link))) {
          pkg.externalLinks = links as PackageRelationship[];
        }
        break;
      }
      case 'extLst':
        pkg.workbookExtPrefix = prefixOf(element.name);
        for (const ext of innerChildren(workbookXml, element, WORKBOOK_PATH)) {
          const xml = workbookXml.slice(ext.start, ext.end);
          const rels = relIds(xml).map(id => workbookRel.get(id));
          if (!rels.every(rel => rel && exists(rel))) continue;
          pkg.workbookExts.push(xml);
          for (const rel of rels as PackageRelationship[]) {
            if (!pkg.extRels.includes(rel)) pkg.extRels.push(rel);
          }
        }
        break;
    }
  }

  pkg.workbookRels = workbookRels.filter(
    relationship =>
      exists(relationship) &&
      !referenced.has(relationship.id) &&
      !WORKBOOK_DROPPED.has(relationship.kind) &&
      !NEEDS_ELEMENT.has(relationship.kind) &&
      !CELL_BOUND.test(relationship.kind)
  );

  const sheetPaths = new Set<string>();
  for (const tag of sheetElements) {
    const rel = workbookRel.get(relationshipIdsIn(tag, pkg.workbookNamespaces)[0] ?? '');
    const name = attribute(tag, 'name');
    const xml = rel && exists(rel) ? withoutCells(files[rel.path]) : undefined;
    if (!rel || name === undefined || xml === undefined) continue;
    sheetPaths.add(rel.path);
    pkg.sheets.set(
      name,
      loadSheet(pkg, rel.path, xml, attribute(tag, 'sheetId') ?? '', text, color, model)
    );
  }

  const excluded = new Set([
    ...sheetPaths,
    WORKBOOK_PATH,
    ...workbookRels.filter(rel => WORKBOOK_DROPPED.has(rel.kind)).map(rel => rel.path),
  ]);
  const visit = (relationship: PackageRelationship): void => {
    const path = relationship.path;
    if (relationship.external || excluded.has(path) || pkg.parts.has(path) || !files[path]) {
      return;
    }
    pkg.parts.set(path, files[path]);
    const relsPath = relationshipsPath(path);
    if (!files[relsPath]) return;
    pkg.parts.set(relsPath, files[relsPath]);
    const rels = parseRelationships(text(relsPath), path);
    pkg.relationships.set(path, rels);
    rels.forEach(visit);
  };
  [
    ...pkg.packageRels,
    ...pkg.workbookRels,
    ...pkg.extRels,
    ...pkg.externalLinks,
    ...pkg.pivotCaches.map(cache => cache.rel),
    ...[...pkg.sheets.values()].flatMap(sheet => sheet.rels),
  ].forEach(visit);

  for (const sheet of pkg.sheets.values()) {
    for (const pivotTable of sheet.pivotTables) {
      const tag = rootTagOf(text(pivotTable.rel.path) ?? '', pivotTable.rel.path);
      pivotTable.name = attribute(tag, 'name') ?? '';
      pivotTable.cacheId = attribute(tag, 'cacheId') ?? '';
    }
  }
  return pkg;
};

const loadSheet = (
  pkg: CarriedPackage,
  path: string,
  xml: string,
  sheetId: string,
  text: (path: string) => string | undefined,
  color: () => ColorResolver,
  model: CarryModel
): CarriedSheet => {
  const rootTag = rootTagOf(xml, path);
  const root = readTag(xml, 0, path);
  const prefix = prefixOf(root?.name ?? '');
  const namespaces = namespacesOf(rootTag);
  const rels = parseRelationships(text(relationshipsPath(path)), path).filter(
    rel => !rel.external && text(rel.path) !== undefined
  );
  const relById = new Map(rels.map(rel => [rel.id, rel]));
  const sheet: CarriedSheet = {
    sheetId,
    namespaces,
    rels: [],
    pivotTables: [],
    extPrefix: '',
    exts: [],
  };

  const dataStart = xml.indexOf(`<${prefix}sheetData`);
  const dataEnd = sheetDataEnd(xml, prefix, path);
  const headEnd = dataStart < 0 ? xml.length : dataStart;
  const head = root ? childElements(xml, root.end, headEnd, path) : [];
  const sheetPr = head.find(element => element.local === 'sheetPr');
  if (sheetPr) sheet.codeName = attribute(xml.slice(sheetPr.start, sheetPr.openEnd), 'codeName');
  const tail = dataEnd < 0 ? [] : childElements(xml, dataEnd, xml.length, path);

  const carry = (rel: PackageRelationship | undefined): void => {
    if (rel && !sheet.rels.includes(rel)) sheet.rels.push(rel);
  };

  const extLst = tail.find(element => element.local === 'extLst');
  if (extLst) {
    const main = xml.slice(dataEnd, extLst.start);
    const linked = new Set([...main.matchAll(LINKED_RULE_ID)].map(match => match[1]));
    sheet.extPrefix = prefixOf(extLst.name);
    for (const ext of innerChildren(xml, extLst, path)) {
      const original = xml.slice(ext.start, ext.end);
      const uri = attribute(xml.slice(ext.start, ext.openEnd), 'uri');
      const kept =
        uri === CONDITIONAL_FORMATTINGS_URI
          ? withoutModeledRules(original, linked, color, model.rules)
          : original;
      if (kept === undefined) continue;
      const referencedRels = relationshipIdsIn(kept, namespaces).map(id => relById.get(id));
      if (!referencedRels.every(Boolean)) continue;
      referencedRels.forEach(carry);
      sheet.exts.push(kept);
    }
  }

  for (const rel of rels) {
    if (!SHEET_IMPLICIT.has(rel.kind)) continue;
    carry(rel);
    if (rel.kind === 'pivotTable') {
      sheet.pivotTables.push({ rel, name: '', cacheId: '', dropped: false });
    }
  }

  const drawingElement = tail.find(element => element.local === 'drawing');
  const drawingId = drawingElement
    ? relationshipIdsIn(xml.slice(drawingElement.start, drawingElement.end), namespaces)[0]
    : undefined;
  const drawing = drawingId === undefined ? undefined : relById.get(drawingId);
  const charts = new Set(
    drawing && model.charts
      ? parseRelationships(text(relationshipsPath(drawing.path)), drawing.path)
          .filter(rel => rel.kind === 'chart' && !rel.external && text(rel.path) !== undefined)
          .map(rel => rel.id)
      : []
  );
  if (drawing && holdsUnmodeledContent(text(drawing.path), drawing.path, charts)) {
    sheet.drawing = drawing;
    carry(drawing);
  }

  for (const rel of rels) {
    if (rel.kind !== 'table') continue;
    const tag = rootTagOf(text(rel.path) ?? '', rel.path);
    const id = attribute(tag, 'id');
    const name = attribute(tag, 'name');
    if (id !== undefined && name !== undefined) pkg.tableNames.set(id, name);
  }
  return sheet;
};
