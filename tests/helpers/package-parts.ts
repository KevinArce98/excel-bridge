import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { XMLValidator } from 'fast-xml-parser';
import { expect } from 'vitest';

export type Files = Map<string, string | Uint8Array>;

export const RELS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const MS_RELS = 'http://schemas.microsoft.com/office';

export const openPackage = (bytes: Uint8Array): Files =>
  new Map(Object.entries(unzipSync(bytes)).filter(([path]) => !path.endsWith('/')));

export const savePackage = (files: Files): Uint8Array =>
  zipSync(
    Object.fromEntries(
      [...files].map(([path, content]) => [
        path,
        typeof content === 'string' ? strToU8(content) : content,
      ])
    )
  );

export const editPackage = (bytes: Uint8Array, edit: (files: Files) => void): Uint8Array => {
  const files = openPackage(bytes);
  edit(files);
  return savePackage(files);
};

export const text = (files: Files, path: string): string => {
  const content = files.get(path);
  if (content === undefined) throw new Error(`No part ${path}`);
  return typeof content === 'string' ? content : strFromU8(content);
};

export const replaceIn = (files: Files, path: string, search: string | RegExp, value: string) => {
  const before = text(files, path);
  const after = before.replace(search, value);
  if (after === before) throw new Error(`${String(search)} not found in ${path}`);
  files.set(path, after);
};

export const addPart = (
  files: Files,
  path: string,
  content: string | Uint8Array,
  contentType?: string
): void => {
  files.set(path, content);
  if (contentType) {
    replaceIn(
      files,
      '[Content_Types].xml',
      '</Types>',
      `<Override PartName="/${path}" ContentType="${contentType}"/></Types>`
    );
  }
};

export const addDefault = (files: Files, extension: string, contentType: string): void =>
  replaceIn(
    files,
    '[Content_Types].xml',
    '</Types>',
    `<Default Extension="${extension}" ContentType="${contentType}"/></Types>`
  );

export const relsPathOf = (path: string): string => {
  if (path === '') return '_rels/.rels';
  const slash = path.lastIndexOf('/');
  return `${path.slice(0, slash + 1)}_rels/${path.slice(slash + 1)}.rels`;
};

export const addRelationship = (
  files: Files,
  source: string,
  id: string,
  type: string,
  target: string,
  external = false
): void => {
  const path = relsPathOf(source);
  const element = `<Relationship Id="${id}" Type="${type}" Target="${target}"${external ? ' TargetMode="External"' : ''}/>`;
  if (!files.has(path)) {
    files.set(
      path,
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${element}</Relationships>`
    );
    return;
  }
  replaceIn(files, path, '</Relationships>', `${element}</Relationships>`);
};

const contentTypeFor = (contentTypes: string, path: string): boolean =>
  contentTypes.includes(`PartName="/${path}"`) ||
  new RegExp(`Extension="${path.slice(path.lastIndexOf('.') + 1)}"`, 'i').test(contentTypes);

const resolve = (directory: string, target: string): string =>
  new URL(target, `file:///${directory}`).pathname.slice(1);

const MAIN_RULES = /<conditionalFormatting\b[\s\S]*?<\/conditionalFormatting>/g;
const SINGLE_WORKBOOK_PARTS = [
  'styles',
  'theme',
  'sharedStrings',
  'person',
  'vbaProject',
  'connections',
  'calcChain',
];
const SINGLE_SHEET_PARTS = ['drawing', 'comments', 'vmlDrawing', 'threadedComment'];

const countOf = (xml: string, pattern: RegExp): number => xml.match(pattern)?.length ?? 0;

const relationshipKinds = (xml: string): string[] =>
  [...xml.matchAll(/\sType="[^"]*\/([^"/]+)"/g)].map(match => match[1]);

const expectOnce = (kinds: string[], wanted: string[], where: string): void => {
  for (const kind of wanted) {
    expect(
      kinds.filter(each => each === kind).length,
      `${kind} relationships of ${where}`
    ).toBeLessThanOrEqual(1);
  }
};

const expectOneExtensionList = (xml: string, path: string): void => {
  const outer = xml.replace(MAIN_RULES, '');
  const lists = [...outer.matchAll(/<((?:[\w.-]+:)?)extLst>([\s\S]*?)<\/\1extLst>/g)];
  expect(lists.length, `extension lists in ${path}`).toBeLessThanOrEqual(1);
  const uris = [...(lists[0]?.[2] ?? '').matchAll(/<(?:[\w.-]+:)?ext\b[^>]*\suri="([^"]+)"/g)].map(
    match => match[1]
  );
  expect(new Set(uris).size, `extension uris in ${path}: ${uris.join(', ')}`).toBe(uris.length);
};

const expectOneOfEach = (files: Files, contentTypes: string): void => {
  const partNames = [...contentTypes.matchAll(/PartName="([^"]+)"/g)].map(match => match[1]);
  expect(new Set(partNames).size, 'content type overrides').toBe(partNames.length);
  const workbook = files.has('xl/workbook.xml') ? text(files, 'xl/workbook.xml') : '';
  expect(countOf(workbook, /<pivotCaches>/g), 'pivotCaches in xl/workbook.xml').toBeLessThanOrEqual(
    1
  );
  expectOneExtensionList(workbook, 'xl/workbook.xml');
  const cacheIds = [...workbook.matchAll(/<pivotCache\s[^>]*?cacheId="([^"]+)"/g)].map(
    match => match[1]
  );
  expect(new Set(cacheIds).size, `pivot cache ids ${cacheIds.join(', ')}`).toBe(cacheIds.length);
  if (files.has('xl/_rels/workbook.xml.rels')) {
    expectOnce(
      relationshipKinds(text(files, 'xl/_rels/workbook.xml.rels')),
      SINGLE_WORKBOOK_PARTS,
      'xl/workbook.xml'
    );
  }
  for (const path of [...files.keys()].filter(name => /^xl\/pivotTables\/[^/]+\.xml$/.test(name))) {
    const cacheId = /<pivotTableDefinition\b[^>]*?\scacheId="([^"]+)"/.exec(text(files, path))?.[1];
    expect(cacheIds, `cache of ${path}`).toContain(cacheId);
  }
  for (const path of [...files.keys()].filter(name => /^xl\/worksheets\/[^/]+\.xml$/.test(name))) {
    const xml = text(files, path);
    expectOneExtensionList(xml, path);
    expect(countOf(xml, /<drawing\s/g), `drawings of ${path}`).toBeLessThanOrEqual(1);
    if (files.has(relsPathOf(path))) {
      expectOnce(relationshipKinds(text(files, relsPathOf(path))), SINGLE_SHEET_PARTS, path);
    }
  }
};

export const expectWellFormedPackage = (bytes: Uint8Array): Files => {
  const files = openPackage(bytes);
  const contentTypes = text(files, '[Content_Types].xml');
  expectOneOfEach(files, contentTypes);
  for (const [path, content] of files) {
    if (path !== '[Content_Types].xml') {
      expect(contentTypeFor(contentTypes, path), `content type of ${path}`).toBe(true);
    }
    if (/\.(xml|rels|vml)$/.test(path)) {
      expect(
        XMLValidator.validate(typeof content === 'string' ? content : strFromU8(content)),
        path
      ).toBe(true);
    }
  }
  for (const relsPath of [...files.keys()].filter(name => name.endsWith('.rels'))) {
    const directory = relsPath.replace(/_rels\/[^/]+$/, '');
    const ids = new Set<string>();
    for (const [element] of text(files, relsPath).matchAll(/<Relationship\b[^>]*>/g)) {
      const id = /Id="([^"]+)"/.exec(element)?.[1] as string;
      expect(ids.has(id), `${relsPath} repeats ${id}`).toBe(false);
      ids.add(id);
      if (/TargetMode="External"/.test(element)) continue;
      const target = /Target="([^"]+)"/.exec(element)?.[1] as string;
      expect(files.has(resolve(directory, target)), `${relsPath} -> ${target}`).toBe(true);
    }
  }
  for (const path of [...files.keys()].filter(name => /^xl\/.*\.xml$/.test(name))) {
    const used = [...text(files, path).matchAll(/\sr:(?:id|embed)="([^"]+)"/g)].map(
      match => match[1]
    );
    if (used.length === 0) continue;
    const rels = files.has(relsPathOf(path)) ? text(files, relsPathOf(path)) : '';
    for (const id of used) expect(rels.includes(`Id="${id}"`), `${path} uses ${id}`).toBe(true);
  }
  return files;
};
