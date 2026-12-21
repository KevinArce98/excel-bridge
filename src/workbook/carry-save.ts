import { isSameSheet } from '../core/shift';
import { escapeXmlAttr } from '../core/xml-escape';
import { decodeText } from '../reader/xml';
import { RELATIONSHIP } from '../template/package';
import { WORKSHEET_SOURCE, setAttribute } from '../template/rows';
import { CONDITIONAL_FORMATTINGS_URI } from '../core/excel2010';
import type { TableDefinition } from '../core/types';
import type { CarriedPackage, CarriedPivotTable, CarriedSheet } from './carry';
import {
  RELATIONSHIPS_NAMESPACE,
  attribute,
  childElements,
  declareNamespaces,
  directoryOf,
  innerChildren,
  namespacesOf,
  prefixesUsedIn,
  relationshipIdsIn,
  relationshipXml,
  relationshipsPath,
  relativeTarget,
  replaceRelationshipIds,
  rootTagOf,
} from './carry-xml';
import type { PackageRelationship } from './carry-xml';
import {
  chartLosesSheet,
  chartPaths,
  removeDrawingElements,
  textOf,
  unitsWithoutMissingSheets,
} from './carry-edit';

export interface CarrySaveSheet {
  name: string;
  carried?: CarriedSheet;
  tables: TableDefinition[];
}

type Parts = Map<string, string | Uint8Array>;

const CONTENT_TYPES = '[Content_Types].xml';
const WORKBOOK = 'xl/workbook.xml';
const WORKBOOK_RELS = 'xl/_rels/workbook.xml.rels';
const SPREADSHEET_MAIN =
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml';
const MACRO_ENABLED_MAIN = 'application/vnd.ms-excel.sheet.macroEnabled.main+xml';
const SLICER_KINDS = new Set(['slicerCache', 'timelineCache', 'slicer', 'timeline']);
const SLICER_FRAME = /drawing\/20(?:10\/slicer|12\/timeslicer)"/;
const PIVOT_TABLE_REF = /<(?:[\w.-]+:)?pivotTable(?=[\s/>])[^>]*>/g;
const PIVOT_CACHE_REF = /<(?:[\w.-]+:)?pivotCache(?=[\s/>])[^>]*>/g;
const EXT_LIST_END = '</extLst>';
const DRAWING_AFTER = /\n?\s*<legacyDrawing[\s/>]|\n?\s*<tableParts[\s/>]/;
const TABLE_ID = /(\stableId\s*=\s*)(?:"([^"]*)"|'([^']*)')/g;
const TAB_ID = /(\stabId\s*=\s*)(?:"([^"]*)"|'([^']*)')/g;
const GENERATED_TABLE = /^xl\/tables\/[^/]+\.xml$/;
const NUMBERED_NAME = /^(.*?)(\d*)(\.[^./]*)?$/;

const textPart = (parts: Parts, path: string): string => {
  const content = parts.get(path);
  return typeof content === 'string' ? content : '';
};

const nextIdAllocator = (xml: string) => {
  let last = 0;
  for (const match of xml.matchAll(/\sId\s*=\s*"rId(\d+)"/g))
    last = Math.max(last, Number(match[1]));
  return () => `rId${++last}`;
};

const appendRelationships = (xml: string, elements: string): string => {
  if (!elements) return xml;
  const close = xml.lastIndexOf('</Relationships>');
  return close < 0
    ? `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${elements}\n</Relationships>`
    : `${xml.slice(0, close).trimEnd()}${elements}\n${xml.slice(close)}`;
};

const insertBefore = (xml: string, pattern: RegExp, text: string): string => {
  const match = pattern.exec(xml);
  if (!match) return xml;
  return xml.slice(0, match.index) + text + xml.slice(match.index);
};

const withAttribute = (xml: string, element: string, name: string, value: string): string => {
  const pattern = new RegExp(`<${element}(?=[\\s/>])[^>]*?(?=\\s*/?>)`);
  const match = pattern.exec(xml);
  if (!match) return xml;
  return (
    xml.slice(0, match.index) +
    setAttribute(match[0], name, value) +
    xml.slice(match.index + match[0].length)
  );
};

const freshName = (path: string, taken: Set<string>): string => {
  const directory = directoryOf(path);
  const file = path.slice(directory.length + (directory ? 1 : 0));
  const [, stem, , extension = ''] = NUMBERED_NAME.exec(file) as RegExpExecArray;
  for (let number = 1; ; number++) {
    const candidate = `${directory ? `${directory}/` : ''}${stem}${number}${extension}`;
    if (!taken.has(candidate)) return candidate;
  }
};

const contentTypeXml = (
  pkg: CarriedPackage,
  parts: Parts,
  emitted: Array<[original: string, final: string]>,
  macros: boolean
): string => {
  let xml = textPart(parts, CONTENT_TYPES);
  const defaults = new Map(
    [...xml.matchAll(/<Default\b[^>]*>/g)].map(([tag]) => [
      (attribute(tag, 'Extension') ?? '').toLowerCase(),
      attribute(tag, 'ContentType'),
    ])
  );
  let additions = '';
  for (const [original, final] of emitted) {
    const extension = original.slice(original.lastIndexOf('.') + 1).toLowerCase();
    const override = pkg.overrides.get(original);
    const type = override ?? pkg.defaults.get(extension);
    if (type === undefined || defaults.get(extension) === type) continue;
    if (override === undefined && !defaults.has(extension) && !original.endsWith('.rels')) {
      defaults.set(extension, type);
      additions += `\n  <Default Extension="${escapeXmlAttr(extension)}" ContentType="${escapeXmlAttr(type)}"/>`;
    } else {
      additions += `\n  <Override PartName="/${escapeXmlAttr(final)}" ContentType="${escapeXmlAttr(type)}"/>`;
    }
  }
  if (macros) xml = xml.replace(SPREADSHEET_MAIN, MACRO_ENABLED_MAIN);
  return insertBefore(xml, /\n?<\/Types>/, additions);
};

const generatedTableIds = (parts: Parts): Map<string, string> => {
  const ids = new Map<string, string>();
  for (const [path, content] of parts) {
    if (!GENERATED_TABLE.test(path) || typeof content !== 'string') continue;
    const tag = rootTagOf(content, path);
    const name = attribute(tag, 'name');
    const id = attribute(tag, 'id');
    if (name !== undefined && id !== undefined) ids.set(name.toLowerCase(), id);
  }
  return ids;
};

const cacheIdsIn = (xml: string): string[] =>
  [...xml.matchAll(PIVOT_CACHE_REF)].flatMap(([tag]) => {
    const id = attribute(tag, 'cacheId');
    return id === undefined ? [] : [id];
  });

const freeCacheIds = (taken: string[], carried: string[]): Map<string, string> => {
  const used = new Set(taken);
  let last = Math.max(0, ...[...taken, ...carried].map(Number).filter(Number.isInteger));
  const ids = new Map<string, string>();
  for (const id of carried) {
    if (used.has(id) && !ids.has(id)) ids.set(id, String(++last));
  }
  return ids;
};

const withCacheIds = (xml: string, ids: Map<string, string>): string =>
  xml.replace(PIVOT_CACHE_REF, tag => {
    const id = ids.get(attribute(tag, 'cacheId') ?? '');
    return id === undefined ? tag : setAttribute(tag, 'cacheId', id);
  });

const rootExtList = (xml: string): { start: number; end: number } | undefined => {
  let end = xml.lastIndexOf('</worksheet>');
  while (end > 0 && /\s/.test(xml[end - 1])) end--;
  if (!xml.startsWith(EXT_LIST_END, end - EXT_LIST_END.length)) return undefined;
  return { start: xml.lastIndexOf('<extLst>', end), end };
};

const withoutSpaceBefore = (xml: string, at: number): number => {
  let start = at;
  while (start > 0 && /\s/.test(xml[start - 1])) start--;
  return start;
};

const drawingPosition = (xml: string): number => {
  const after = DRAWING_AFTER.exec(xml);
  if (after) return after.index;
  const list = rootExtList(xml);
  return withoutSpaceBefore(xml, list ? list.start : xml.lastIndexOf('</worksheet>'));
};

const openTagOf = (xml: string, element: { start: number; openEnd: number }): string =>
  xml.slice(element.start, element.openEnd);

const withDeclarations = (element: string, inherited: Map<string, string>): string => {
  const own = namespacesOf(element.slice(0, element.indexOf('>') + 1));
  let additions = '';
  for (const prefix of prefixesUsedIn(element)) {
    const uri = inherited.get(prefix);
    if (uri !== undefined && !own.has(prefix)) {
      additions += ` xmlns:${prefix}="${escapeXmlAttr(uri)}"`;
    }
  }
  const nameEnd = element.search(/[\s/>]/);
  return element.slice(0, nameEnd) + additions + element.slice(nameEnd);
};

const uriOf = (ext: string): string | undefined =>
  attribute(ext.slice(0, ext.indexOf('>') + 1), 'uri');

const withCarriedRules = (target: string, source: string, path: string): string => {
  const [ext] = childElements(source, 0, source.length, path);
  const container = innerChildren(source, ext, path).find(
    child => child.local === 'conditionalFormattings'
  );
  const close = target.lastIndexOf('</x14:conditionalFormattings>');
  if (!container || close < 0) return target;
  const inherited = new Map([
    ...namespacesOf(openTagOf(source, ext)),
    ...namespacesOf(openTagOf(source, container)),
  ]);
  for (const [prefix, uri] of namespacesOf(target.slice(0, target.indexOf('>') + 1))) {
    if (inherited.get(prefix) === uri) inherited.delete(prefix);
  }
  const rules = innerChildren(source, container, path)
    .map(child => withDeclarations(source.slice(child.start, child.end), inherited))
    .join('');
  return target.slice(0, close) + rules + target.slice(close);
};

const mergedExtList = (list: string, carried: string[], path: string): string => {
  const open = list.slice(0, list.indexOf('>') + 1);
  const exts = childElements(list, open.length, list.length - EXT_LIST_END.length, path).map(
    element => list.slice(element.start, element.end)
  );
  const added: string[] = [];
  for (const ext of carried) {
    const index = exts.findIndex(other => uriOf(other) === uriOf(ext));
    if (index < 0) added.push(ext);
    else if (uriOf(ext) === CONDITIONAL_FORMATTINGS_URI) {
      exts[index] = withCarriedRules(exts[index], ext, path);
    }
  }
  return `${open}${[...exts, ...added].join('')}${EXT_LIST_END}`;
};

export const hasMacros = (pkg: CarriedPackage): boolean =>
  pkg.workbookRels.some(rel => rel.kind === 'vbaProject');

export const keepsDrawing = (sheet: { carried?: CarriedSheet }): boolean =>
  sheet.carried?.drawing !== undefined;

export const applyCarriedPackage = (
  pkg: CarriedPackage,
  sheets: CarrySaveSheet[],
  parts: Parts
): void => {
  const sheetNames = sheets.map(sheet => sheet.name);
  const hasSheet = (name: string) => sheetNames.some(other => isSameSheet(other, name));
  const derived = new Map<string, string>();

  const sourceAlive = (path: string): boolean =>
    [...(textOf(pkg, path) ?? '').matchAll(WORKSHEET_SOURCE)].every(([tag]) => {
      const sheet = attribute(tag, 'sheet');
      return sheet === undefined || hasSheet(sheet);
    });
  const liveCacheIds = new Set(
    pkg.pivotCaches
      .filter(cache => !cache.dropped && sourceAlive(cache.rel.path))
      .map(cache => cache.cacheId)
  );
  const livePivots = new Map<CarriedSheet, CarriedPivotTable[]>();
  const newSheetIds = new Map<string, number>();
  sheets.forEach((sheet, index) => {
    if (!sheet.carried) return;
    newSheetIds.set(sheet.carried.sheetId, index + 1);
    livePivots.set(
      sheet.carried,
      sheet.carried.pivotTables.filter(pivot => !pivot.dropped && liveCacheIds.has(pivot.cacheId))
    );
  });
  const usedCacheIds = new Set([...livePivots.values()].flat().map(pivot => pivot.cacheId));
  const caches = pkg.pivotCaches.filter(
    cache => usedCacheIds.has(cache.cacheId) && liveCacheIds.has(cache.cacheId)
  );
  const cachePaths = new Set(caches.map(cache => cache.rel.path));
  const mainCachePaths = new Set(pkg.pivotCaches.map(cache => cache.rel.path));

  const tableNames = new Set(
    sheets.flatMap(sheet => sheet.tables.map(entry => entry.name.toLowerCase()))
  );
  const tableIds = generatedTableIds(parts);
  let slicersAlive = true;
  for (const rel of pkg.extRels) {
    if (rel.kind !== 'slicerCache' && rel.kind !== 'timelineCache') continue;
    const xml = textOf(pkg, rel.path) ?? '';
    for (const [tag] of xml.matchAll(PIVOT_TABLE_REF)) {
      const host = sheets.find(sheet => sheet.carried?.sheetId === attribute(tag, 'tabId'));
      const name = attribute(tag, 'name');
      const alive =
        host?.carried && livePivots.get(host.carried)?.some(pivot => pivot.name === name);
      if (!alive) slicersAlive = false;
    }
    for (const match of xml.matchAll(TABLE_ID)) {
      const name = pkg.tableNames.get(decodeText(match[2] ?? match[3]));
      if (name === undefined || !tableNames.has(name.toLowerCase())) slicersAlive = false;
    }
    derived.set(
      rel.path,
      xml
        .replace(TAB_ID, (whole, lead: string, double?: string, single?: string) => {
          const number = newSheetIds.get(decodeText(double ?? single ?? ''));
          return number === undefined ? whole : `${lead}"${number}"`;
        })
        .replace(TABLE_ID, (whole, lead: string, double?: string, single?: string) => {
          const name = pkg.tableNames.get(decodeText(double ?? single ?? ''));
          const id = name === undefined ? undefined : tableIds.get(name.toLowerCase());
          return id === undefined ? whole : `${lead}"${id}"`;
        })
    );
  }

  const lostCharts = new Set(
    chartPaths(pkg).filter(path => chartLosesSheet(textOf(pkg, path) ?? '', sheetNames))
  );
  const keepRel = (rel: PackageRelationship): boolean => {
    if (SLICER_KINDS.has(rel.kind)) return slicersAlive;
    if (rel.kind === 'pivotCacheDefinition') {
      return cachePaths.has(rel.path) || !mainCachePaths.has(rel.path);
    }
    return true;
  };

  const sheetPlans = sheets.map(sheet => {
    const carried = sheet.carried;
    if (!carried) return undefined;
    const live = new Set(livePivots.get(carried)?.map(pivot => pivot.rel));
    const rels = carried.rels.filter(rel =>
      rel.kind === 'pivotTable' ? live.has(rel) : keepRel(rel)
    );
    if (carried.drawing && rels.includes(carried.drawing)) {
      const path = carried.drawing.path;
      const drawingRels = pkg.relationships.get(path) ?? [];
      const lostIds = new Set(
        drawingRels.filter(rel => lostCharts.has(rel.path)).map(rel => rel.id)
      );
      const original = textOf(pkg, path) ?? '';
      const next = removeDrawingElements(
        original,
        path,
        element =>
          (!slicersAlive && SLICER_FRAME.test(element)) ||
          relationshipIdsIn(element, namespacesOf(rootTagOf(original, path))).some(id =>
            lostIds.has(id)
          )
      );
      if (next !== original) derived.set(path, next);
    }
    const kept = new Set(rels.map(rel => rel.id));
    const exts = carried.exts
      .flatMap(ext => unitsWithoutMissingSheets(ext, sheetNames) ?? [])
      .filter(ext => relationshipIdsIn(ext, carried.namespaces).every(id => kept.has(id)));
    return { carried, rels, exts };
  });

  const workbookExts = pkg.workbookExts.filter(ext =>
    relationshipIdsIn(ext, pkg.workbookNamespaces).every(id => {
      const rel = pkg.extRels.find(candidate => candidate.id === id);
      return rel !== undefined && keepRel(rel);
    })
  );
  const workbookExtIds = new Set(
    workbookExts.flatMap(ext => relationshipIdsIn(ext, pkg.workbookNamespaces))
  );
  const extRels = pkg.extRels.filter(rel => workbookExtIds.has(rel.id));
  const cacheIds = freeCacheIds(cacheIdsIn(textPart(parts, WORKBOOK)), [
    ...caches.map(cache => cache.cacheId),
    ...workbookExts.flatMap(cacheIdsIn),
  ]);
  for (const pivot of [...livePivots.values()].flat()) {
    const id = cacheIds.get(pivot.cacheId);
    if (id === undefined) continue;
    const xml = textOf(pkg, pivot.rel.path) ?? '';
    const tag = rootTagOf(xml, pivot.rel.path);
    derived.set(pivot.rel.path, xml.replace(tag, setAttribute(tag, 'cacheId', id)));
  }

  const roots = [
    ...pkg.packageRels,
    ...pkg.workbookRels,
    ...pkg.externalLinks,
    ...caches.map(cache => cache.rel),
    ...extRels,
    ...sheetPlans.flatMap(plan => plan?.rels ?? []),
  ];
  const drawingPaths = new Set(
    sheets.flatMap(sheet => (sheet.carried?.drawing ? [sheet.carried.drawing.path] : []))
  );
  const relationshipsOf = (path: string): PackageRelationship[] => {
    const rels = pkg.relationships.get(path) ?? [];
    const current = derived.get(path) ?? pkg.parts.get(path);
    if (!drawingPaths.has(path) || typeof current !== 'string') return rels;
    const used = new Set(relationshipIdsIn(current, namespacesOf(rootTagOf(current, path))));
    return rels.filter(rel => used.has(rel.id));
  };
  const collected: string[] = [];
  const seen = new Set<string>();
  const visit = (rel: PackageRelationship): void => {
    if (rel.external || seen.has(rel.path) || !pkg.parts.has(rel.path)) return;
    seen.add(rel.path);
    collected.push(rel.path);
    relationshipsOf(rel.path).forEach(visit);
  };
  roots.forEach(visit);

  const taken = new Set([...parts.keys(), ...collected]);
  const finalPath = new Map<string, string>();
  for (const path of collected) {
    if (!parts.has(path)) {
      finalPath.set(path, path);
      continue;
    }
    const renamed = freshName(path, taken);
    taken.add(renamed);
    finalPath.set(path, renamed);
  }
  const final = (path: string) => finalPath.get(path) ?? path;

  const emitted: Array<[string, string]> = [];
  for (const path of collected) {
    parts.set(final(path), derived.get(path) ?? (pkg.parts.get(path) as string | Uint8Array));
    emitted.push([path, final(path)]);
    const rels = pkg.relationships.get(path);
    const original = pkg.parts.get(relationshipsPath(path));
    if (!rels || original === undefined) continue;
    const kept = new Set(relationshipsOf(path).map(rel => rel.id));
    const retarget = rels.filter(rel => !rel.external && final(rel.path) !== rel.path);
    const relsTarget = relationshipsPath(final(path));
    if (kept.size === rels.length && retarget.length === 0) {
      parts.set(relsTarget, original);
      continue;
    }
    const byId = new Map(rels.map(rel => [rel.id, rel]));
    const xml = (textOf(pkg, relationshipsPath(path)) ?? '').replace(RELATIONSHIP, element => {
      const rel = byId.get(attribute(element, 'Id') ?? '');
      if (!rel) return element;
      if (!kept.has(rel.id)) return '';
      return rel.external || final(rel.path) === rel.path
        ? element
        : setAttribute(
            element,
            'Target',
            relativeTarget(directoryOf(final(path)), final(rel.path))
          );
    });
    parts.set(relsTarget, xml);
  }

  const addRelationships = (
    relsPath: string,
    sourceDirectory: string,
    rels: PackageRelationship[]
  ): Map<string, string> => {
    const ids = new Map<string, string>();
    const xml = textPart(parts, relsPath);
    const nextId = nextIdAllocator(xml);
    let elements = '';
    for (const rel of rels) {
      if (!seen.has(rel.path)) continue;
      const id = nextId();
      ids.set(rel.id, id);
      elements += `\n  ${relationshipXml(id, rel.type, relativeTarget(sourceDirectory, final(rel.path)))}`;
    }
    if (elements) parts.set(relsPath, appendRelationships(xml, elements));
    return ids;
  };

  addRelationships('_rels/.rels', '', pkg.packageRels);
  const workbookIds = addRelationships(WORKBOOK_RELS, 'xl', [
    ...pkg.workbookRels,
    ...pkg.externalLinks,
    ...caches.map(cache => cache.rel),
    ...extRels,
  ]);

  let workbookXml = textPart(parts, WORKBOOK);
  let fragments = '';
  if (pkg.externalLinks.length > 0 && pkg.externalLinks.every(rel => seen.has(rel.path))) {
    const references = pkg.externalLinks
      .map(rel => `<externalReference r:id="${workbookIds.get(rel.id)}"/>`)
      .join('');
    const block = `\n  <externalReferences>${references}</externalReferences>`;
    workbookXml = insertBefore(workbookXml, /(?<=<\/sheets>)/, block);
  }
  let tail = '';
  if (caches.length > 0) {
    const entries = caches
      .map(
        cache =>
          `<pivotCache cacheId="${escapeXmlAttr(cacheIds.get(cache.cacheId) ?? cache.cacheId)}" r:id="${workbookIds.get(cache.rel.id)}"/>`
      )
      .join('');
    fragments += entries;
    if (workbookXml.includes('</pivotCaches>')) {
      workbookXml = workbookXml.replace('</pivotCaches>', `${entries}</pivotCaches>`);
    } else {
      tail += `\n  <pivotCaches>${entries}</pivotCaches>`;
    }
  }
  if (workbookExts.length > 0) {
    const exts = workbookExts
      .map(ext =>
        withCacheIds(replaceRelationshipIds(ext, pkg.workbookNamespaces, workbookIds), cacheIds)
      )
      .join('');
    const prefix = pkg.workbookExtPrefix;
    tail += `\n  <${prefix}extLst>${exts}</${prefix}extLst>`;
  }
  fragments += tail;
  workbookXml = insertBefore(workbookXml, /\n?<\/workbook>/, tail);
  if (pkg.workbookCodeName !== undefined) {
    workbookXml = withAttribute(workbookXml, 'workbookPr', 'codeName', pkg.workbookCodeName);
  }
  parts.set(WORKBOOK, declareNamespaces(workbookXml, fragments, pkg.workbookNamespaces));

  sheetPlans.forEach((plan, index) => {
    if (!plan) return;
    const sheetPath = `xl/worksheets/sheet${index + 1}.xml`;
    let xml = textPart(parts, sheetPath);
    if (!xml) return;
    const ids = addRelationships(relationshipsPath(sheetPath), 'xl/worksheets', plan.rels);
    let fragments = '';
    const drawing = plan.carried.drawing;
    if (drawing && ids.has(drawing.id)) {
      const element = `\n  <drawing r:id="${ids.get(drawing.id)}"/>`;
      fragments += element;
      const at = drawingPosition(xml);
      xml = xml.slice(0, at) + element + xml.slice(at);
    }
    if (plan.exts.length > 0) {
      const exts = plan.exts.map(ext => replaceRelationshipIds(ext, plan.carried.namespaces, ids));
      const existing = rootExtList(xml);
      if (existing) {
        const merged = mergedExtList(xml.slice(existing.start, existing.end), exts, sheetPath);
        fragments += merged;
        xml = xml.slice(0, existing.start) + merged + xml.slice(existing.end);
      } else {
        const prefix = plan.carried.extPrefix;
        const block = `\n  <${prefix}extLst>${exts.join('')}</${prefix}extLst>`;
        fragments += block;
        xml = insertBefore(xml, /\n?<\/worksheet>/, block);
      }
    }
    if (plan.carried.codeName !== undefined) {
      xml = /<sheetPr[\s/>]/.test(xml)
        ? withAttribute(xml, 'sheetPr', 'codeName', plan.carried.codeName)
        : xml.replace(
            /(<worksheet\b[^>]*>)/,
            `$1\n  <sheetPr codeName="${escapeXmlAttr(plan.carried.codeName)}"/>`
          );
    }
    const namespaces = new Map([...plan.carried.namespaces, ['r', RELATIONSHIPS_NAMESPACE]]);
    parts.set(sheetPath, declareNamespaces(xml, fragments, namespaces));
  });

  parts.set(CONTENT_TYPES, contentTypeXml(pkg, parts, emitted, hasMacros(pkg)));
};
