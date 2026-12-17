import { ExcelBridgeError, limitExceeded } from '../core/errors';

const INCOMPLETE = -1;

const malformed = (detail: string): ExcelBridgeError =>
  new ExcelBridgeError('INVALID_FILE', `Malformed XML: ${detail}`);

const isNameEnd = (code: number): boolean =>
  code === 0x3e ||
  code === 0x2f ||
  code === 0x20 ||
  code === 0x09 ||
  code === 0x0a ||
  code === 0x0d;

const tagEnd = (text: string, from: number): number => {
  let quote = 0;
  for (let index = from; index < text.length; index++) {
    const code = text.charCodeAt(index);
    if (quote) {
      if (code === quote) quote = 0;
    } else if (code === 0x22 || code === 0x27) {
      quote = code;
    } else if (code === 0x3e) {
      return index;
    }
  }
  return INCOMPLETE;
};

const markupEnd = (text: string, lessThan: number): number => {
  if (text.startsWith('<!--', lessThan)) {
    const end = text.indexOf('-->', lessThan + 4);
    return end < 0 ? INCOMPLETE : end + 2;
  }
  if (text.startsWith('<![CDATA[', lessThan)) {
    const end = text.indexOf(']]>', lessThan + 9);
    return end < 0 ? INCOMPLETE : end + 2;
  }
  if (text.startsWith('<?', lessThan)) {
    const end = text.indexOf('?>', lessThan + 2);
    return end < 0 ? INCOMPLETE : end + 1;
  }
  if (text.startsWith('<!', lessThan)) {
    if (text.length - lessThan < 9) return INCOMPLETE;
    throw malformed('DOCTYPE and other declarations are not supported');
  }
  return tagEnd(text, lessThan + 1);
};

const nameAt = (text: string, from: number): string | undefined => {
  let end = from;
  while (end < text.length && !isNameEnd(text.charCodeAt(end))) end++;
  return end < text.length ? text.slice(from, end) : undefined;
};

const closingTagEnd = (text: string, from: number, name: string): number => {
  const closing = `</${name}`;
  let cursor = from;
  for (;;) {
    const lessThan = text.indexOf('<', cursor);
    if (lessThan < 0) return INCOMPLETE;
    if (text.startsWith(closing, lessThan)) {
      const after = lessThan + closing.length;
      if (after >= text.length) return INCOMPLETE;
      if (isNameEnd(text.charCodeAt(after))) {
        const end = text.indexOf('>', after);
        return end < 0 ? INCOMPLETE : end;
      }
    }
    const end = markupEnd(text, lessThan);
    if (end === INCOMPLETE) return INCOMPLETE;
    cursor = end + 1;
  }
};

export async function* scanElements(
  chunks: AsyncIterable<string>,
  localName: string,
  containerName: string,
  maxBufferedChars: number
): AsyncGenerator<string> {
  let buffer = '';
  let cursor = 0;
  let prefix: string | undefined;
  let rootName = '';

  const tooLong = (characters: number): void => {
    if (characters > maxBufferedChars) {
      throw limitExceeded(
        'maxPartBytes',
        maxBufferedChars,
        `A <${localName}> element holds at least ${characters} characters`
      );
    }
  };

  const nextElement = (): string | null | undefined => {
    for (;;) {
      const lessThan = buffer.indexOf('<', cursor);
      if (lessThan < 0) {
        cursor = buffer.length;
        return undefined;
      }
      cursor = lessThan;
      const marker = buffer.charCodeAt(lessThan + 1);
      if (Number.isNaN(marker)) return undefined;

      if (marker === 0x2f) {
        const name = nameAt(buffer, lessThan + 2);
        if (name === undefined) return undefined;
        if (prefix !== undefined && (name === prefix + containerName || name === rootName)) {
          return null;
        }
      } else if (marker !== 0x21 && marker !== 0x3f) {
        const name = nameAt(buffer, lessThan + 1);
        if (name === undefined) return undefined;
        if (prefix === undefined) {
          const colon = name.indexOf(':');
          prefix = colon > 0 ? name.slice(0, colon + 1) : '';
          rootName = name;
        } else if (name === prefix + containerName) {
          const openEnd = tagEnd(buffer, lessThan + 1 + name.length);
          if (openEnd === INCOMPLETE) return undefined;
          if (buffer.charCodeAt(openEnd - 1) === 0x2f) return null;
        } else if (name === prefix + localName) {
          const openEnd = tagEnd(buffer, lessThan + 1 + name.length);
          if (openEnd === INCOMPLETE) return undefined;
          const end =
            buffer.charCodeAt(openEnd - 1) === 0x2f
              ? openEnd
              : closingTagEnd(buffer, openEnd + 1, name);
          if (end === INCOMPLETE) return undefined;
          cursor = end + 1;
          return buffer.slice(lessThan, end + 1);
        }
      }

      const end = markupEnd(buffer, lessThan);
      if (end === INCOMPLETE) return undefined;
      cursor = end + 1;
    }
  };

  for await (const chunk of chunks) {
    buffer = cursor > 0 ? buffer.slice(cursor) + chunk : buffer + chunk;
    cursor = 0;
    for (;;) {
      const element = nextElement();
      if (element === null) return;
      if (element === undefined) break;
      tooLong(element.length);
      yield element;
    }
    tooLong(buffer.length - cursor);
  }

  if (prefix === undefined) throw malformed('no root element');
  if (/\S/.test(buffer.slice(cursor))) throw malformed(`<${rootName}> is not closed`);
}
