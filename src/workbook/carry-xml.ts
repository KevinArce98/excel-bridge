import { escapeXmlAttr } from '../core/xml-escape';
import { relationshipsPathFor, resolvePartPath } from '../core/package-paths';
import { decodeText } from '../reader/xml';
import { RELATIONSHIP } from '../template/package';
import { attributeOf, readTag } from '../template/sheet-xml';

export interface PackageRelationship {
  id: string;
  type: string;
  kind: string;
  target: string;
  external: boolean;
  path: string;
}

export interface XmlElement {
  name: string;
  local: string;
  start: number;
  openEnd: number;
  end: number;
}

export const RELATIONSHIPS_NAMESPACE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

const RELATIONSHIPS_NAMESPACES = new Set([
  RELATIONSHIPS_NAMESPACE,
  'http://purl.oclc.org/ooxml/officeDocument/relationships',
]);

const NAMESPACE_DECLARATION = /\sxmlns:([\w.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
const PREFIXED_NAME = /<\/?([A-Za-z_][\w.-]*):|\s([A-Za-z_][\w.-]*):[\w.-]+\s*=/g;
const PREFIXED_ATTRIBUTE = /\s([\w.-]+):([\w.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;

export const attribute = (tag: string, name: string): string | undefined => {
  const raw = attributeOf(tag, name);
  return raw === undefined ? undefined : decodeText(raw);
};

export const localName = (name: string): string => name.slice(name.indexOf(':') + 1);

export const prefixOf = (name: string): string => name.slice(0, name.indexOf(':') + 1);

export const directoryOf = (path: string): string =>
  path.slice(0, Math.max(path.lastIndexOf('/'), 0));

export const relationshipsPath = (path: string): string =>
  path === '' ? '_rels/.rels' : relationshipsPathFor(path);

export const relativeTarget = (fromDirectory: string, path: string): string => {
  const from = fromDirectory.split('/').filter(Boolean);
  const to = path.split('/');
  let common = 0;
  while (common < from.length && common < to.length - 1 && from[common] === to[common]) common++;
  return [...from.slice(common).map(() => '..'), ...to.slice(common)].join('/');
};

export const parseRelationships = (
  xml: string | undefined,
  sourcePath: string
): PackageRelationship[] =>
  (xml?.match(RELATIONSHIP) ?? []).flatMap(element => {
    const id = attributeOf(element, 'Id');
    const type = attributeOf(element, 'Type');
    const target = attributeOf(element, 'Target');
    if (id === undefined || type === undefined || target === undefined) return [];
    const decodedType = decodeText(type);
    const decodedTarget = decodeText(target);
    const external = attributeOf(element, 'TargetMode') === 'External';
    return [
      {
        id: decodeText(id),
        type: decodedType,
        kind: decodedType.slice(decodedType.lastIndexOf('/') + 1),
        target: decodedTarget,
        external,
        path: external ? '' : resolvePartPath(directoryOf(sourcePath), decodedTarget),
      },
    ];
  });

export const relationshipXml = (
  id: string,
  type: string,
  target: string,
  external = false
): string =>
  `<Relationship Id="${escapeXmlAttr(id)}" Type="${escapeXmlAttr(type)}" Target="${escapeXmlAttr(target)}"${external ? ' TargetMode="External"' : ''}/>`;

export const childElements = (
  xml: string,
  from: number,
  to: number,
  path: string
): XmlElement[] => {
  const children: XmlElement[] = [];
  let depth = 0;
  let current: XmlElement | undefined;
  let cursor = from;
  for (;;) {
    const tag = readTag(xml, cursor, path);
    if (!tag || tag.start >= to) break;
    cursor = tag.end;
    if (tag.closing) {
      depth--;
      if (depth < 0) break;
      if (depth === 0 && current) {
        current.end = tag.end;
        children.push(current);
        current = undefined;
      }
      continue;
    }
    if (tag.selfClosing) {
      if (depth === 0) {
        children.push({
          name: tag.name,
          local: localName(tag.name),
          start: tag.start,
          openEnd: tag.end,
          end: tag.end,
        });
      }
      continue;
    }
    if (depth === 0) {
      current = {
        name: tag.name,
        local: localName(tag.name),
        start: tag.start,
        openEnd: tag.end,
        end: tag.end,
      };
    }
    depth++;
  }
  return children;
};

export const rootChildren = (xml: string, path: string): XmlElement[] => {
  const root = readTag(xml, 0, path);
  return root && !root.closing ? childElements(xml, root.end, xml.length, path) : [];
};

export const innerChildren = (xml: string, element: XmlElement, path: string): XmlElement[] =>
  element.openEnd === element.end ? [] : childElements(xml, element.openEnd, element.end, path);

export const rootTagOf = (xml: string, path: string): string => {
  const root = readTag(xml, 0, path);
  return root ? xml.slice(root.start, root.end) : '';
};

export const namespacesOf = (tag: string): Map<string, string> => {
  const namespaces = new Map<string, string>();
  for (const match of tag.matchAll(NAMESPACE_DECLARATION)) {
    namespaces.set(match[1], match[2] ?? match[3]);
  }
  return namespaces;
};

export const prefixesUsedIn = (xml: string): Set<string> => {
  const prefixes = new Set<string>();
  for (const match of xml.matchAll(PREFIXED_NAME)) {
    const prefix = match[1] ?? match[2];
    if (prefix !== 'xmlns' && prefix !== 'xml') prefixes.add(prefix);
  }
  return prefixes;
};

export const declareNamespaces = (
  xml: string,
  fragments: string,
  namespaces: Map<string, string>
): string => {
  const root = readTag(xml, 0, 'part') as NonNullable<ReturnType<typeof readTag>>;
  const tag = xml.slice(root.start, root.end);
  const declared = namespacesOf(tag);
  let additions = '';
  for (const prefix of prefixesUsedIn(fragments)) {
    const uri = namespaces.get(prefix);
    if (uri === undefined || declared.has(prefix)) continue;
    declared.set(prefix, uri);
    additions += ` xmlns:${prefix}="${uri}"`;
  }
  if (!additions) return xml;
  const nameEnd = root.start + 1 + root.name.length;
  return xml.slice(0, nameEnd) + additions + xml.slice(nameEnd);
};

export const relationshipIdsIn = (xml: string, namespaces: Map<string, string>): string[] => {
  const scoped = new Map([...namespaces, ...namespacesOf(xml)]);
  const ids: string[] = [];
  for (const match of xml.matchAll(PREFIXED_ATTRIBUTE)) {
    if (RELATIONSHIPS_NAMESPACES.has(scoped.get(match[1]) ?? ''))
      ids.push(decodeText(match[3] ?? match[4]));
  }
  return ids;
};

export const replaceRelationshipIds = (
  xml: string,
  namespaces: Map<string, string>,
  ids: Map<string, string>
): string => {
  const scoped = new Map([...namespaces, ...namespacesOf(xml)]);
  return xml.replace(
    PREFIXED_ATTRIBUTE,
    (attribute, prefix: string, name: string, double?: string, single?: string) => {
      const next = ids.get(decodeText(double ?? single ?? ''));
      return RELATIONSHIPS_NAMESPACES.has(scoped.get(prefix) ?? '') && next !== undefined
        ? ` ${prefix}:${name}="${escapeXmlAttr(next)}"`
        : attribute;
    }
  );
};
