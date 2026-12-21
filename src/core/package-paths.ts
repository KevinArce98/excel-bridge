import { invalidInput } from './errors';

export const relationshipIdOf = (element: unknown): string | undefined => {
  if (!element || typeof element !== 'object') return undefined;
  for (const [key, value] of Object.entries(element)) {
    if ((key === 'id' || key.endsWith(':id')) && typeof value === 'string') return value;
  }
  return undefined;
};

export const resolvePartPath = (baseDirectory: string, target: string): string => {
  const segments = target.startsWith('/') ? [] : baseDirectory.split('/').filter(Boolean);
  for (const segment of target.split('/')) {
    if (segment === '..') segments.pop();
    else if (segment && segment !== '.') segments.push(segment);
  }
  return segments.join('/');
};

export const toBytes = (input: Uint8Array | ArrayBuffer, format = '.xlsx'): Uint8Array => {
  if (input instanceof Uint8Array) return input;
  if (input instanceof ArrayBuffer) return new Uint8Array(input);
  throw invalidInput(`Expected a Uint8Array or an ArrayBuffer with the ${format} bytes`);
};

export const relationshipsPathFor = (partPath: string): string => {
  const slash = partPath.lastIndexOf('/');
  const name = partPath.slice(slash + 1);
  return name ? `${partPath.slice(0, slash + 1)}_rels/${name}.rels` : partPath;
};
