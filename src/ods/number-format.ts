import { escapeXml } from '../core/xml-escape';
import type { XmlElement } from '../reader/xml';

const SAFE_LITERAL = /^[ \-():]*$/;
const SAFE_DATE_LITERAL = /^[ \-():/.,]*$/;
const MAX_DIGITS = 30;

const COLOR_NAMES: Record<string, string> = {
  '#000000': 'Black',
  '#0000ff': 'Blue',
  '#00ffff': 'Cyan',
  '#00ff00': 'Green',
  '#ff00ff': 'Magenta',
  '#ff0000': 'Red',
  '#ffffff': 'White',
  '#ffff00': 'Yellow',
};

const COLOR_CODES: Record<string, string> = {
  black: '#000000',
  blue: '#0000ff',
  cyan: '#00ffff',
  green: '#00ff00',
  magenta: '#ff00ff',
  red: '#ff0000',
  white: '#ffffff',
  yellow: '#ffff00',
};

const elementsOf = (node: XmlElement): XmlElement[] =>
  node.children.filter((child): child is XmlElement => typeof child !== 'string');

const textOf = (node: XmlElement): string =>
  node.children.map(child => (typeof child === 'string' ? child : textOf(child))).join('');

const countOf = (value: string | undefined, fallback: number): number => {
  const count = Number(value);
  return Number.isInteger(count) && count >= 0 ? Math.min(count, MAX_DIGITS) : fallback;
};

const literal = (text: string, dateLike: boolean): string =>
  (dateLike ? SAFE_DATE_LITERAL : SAFE_LITERAL).test(text)
    ? text
    : text.includes('"')
      ? text.replace(/[\s\S]/g, character => `\\${character}`)
      : `"${text}"`;

const integerPattern = (attributes: Record<string, string>): string => {
  const digits = countOf(attributes['number:min-integer-digits'], 1);
  const integer = digits > 0 ? '0'.repeat(digits) : '#';
  if (attributes['number:grouping'] !== 'true') return integer;
  return integer.length < 4
    ? `#,${integer.padStart(3, '#')}`
    : `${integer.slice(0, -3)},${integer.slice(-3)}`;
};

const decimalPattern = (attributes: Record<string, string>): string => {
  const places = countOf(attributes['number:decimal-places'], 0);
  const minimum = Math.min(
    countOf(
      attributes['number:min-decimal-places'] ?? attributes['loext:min-decimal-places'],
      places
    ),
    places
  );
  return places > 0 ? `.${'0'.repeat(minimum)}${'#'.repeat(places - minimum)}` : '';
};

const scaling = (factor: string | undefined): string => {
  const thousands = Math.log10(Number(factor)) / 3;
  return Number.isInteger(thousands) && thousands > 0 && thousands <= 3
    ? ','.repeat(thousands)
    : '';
};

const numberPattern = (attributes: Record<string, string>): string =>
  attributes['number:decimal-places'] === undefined && attributes['number:grouping'] !== 'true'
    ? 'General'
    : `${integerPattern(attributes)}${decimalPattern(attributes)}${scaling(attributes['number:display-factor'])}`;

const isDateStyle = (style: XmlElement): boolean =>
  style.name === 'number:date-style' || style.name === 'number:time-style';

const sectionOf = (style: XmlElement): string | undefined => {
  const dateLike = isDateStyle(style);
  const percentage = style.name === 'number:percentage-style';
  const elapsed = style.attributes['number:truncate-on-overflow'] === 'false';
  let elapsedUsed = false;
  const bracketed = (token: string): string => {
    if (!elapsed || elapsedUsed) return token;
    elapsedUsed = true;
    return `[${token}]`;
  };
  let code = '';
  for (const part of elementsOf(style)) {
    const attributes = part.attributes;
    const long = attributes['number:style'] === 'long';
    switch (part.name) {
      case 'number:number':
        code += numberPattern(attributes);
        break;
      case 'number:scientific-number':
        code += `${integerPattern({ ...attributes, 'number:grouping': '' })}${decimalPattern(attributes)}E+${'0'.repeat(Math.max(1, countOf(attributes['number:min-exponent-digits'], 2)))}`;
        break;
      case 'number:fraction': {
        const whole =
          attributes['number:min-integer-digits'] === undefined
            ? ''
            : `${integerPattern(attributes)} `;
        const denominator = Number(attributes['number:denominator-value']);
        code += `${whole}${'?'.repeat(Math.max(1, countOf(attributes['number:min-numerator-digits'], 1)))}/${
          Number.isInteger(denominator) && denominator > 0
            ? denominator
            : '?'.repeat(Math.max(1, countOf(attributes['number:min-denominator-digits'], 1)))
        }`;
        break;
      }
      case 'number:text': {
        const text = textOf(part);
        code += percentage
          ? text
              .split('%')
              .map(piece => literal(piece, false))
              .join('%')
          : literal(text, dateLike);
        break;
      }
      case 'number:currency-symbol':
        code += literal(textOf(part), false);
        break;
      case 'number:text-content':
        code += '@';
        break;
      case 'number:year':
        code += long ? 'yyyy' : 'yy';
        break;
      case 'number:month':
        code +=
          attributes['number:textual'] === 'true' ? (long ? 'mmmm' : 'mmm') : long ? 'mm' : 'm';
        break;
      case 'number:day':
        code += long ? 'dd' : 'd';
        break;
      case 'number:day-of-week':
        code += long ? 'dddd' : 'ddd';
        break;
      case 'number:hours':
        code += bracketed(long ? 'hh' : 'h');
        break;
      case 'number:minutes':
        code += bracketed(long ? 'mm' : 'm');
        break;
      case 'number:seconds': {
        const places = countOf(attributes['number:decimal-places'], 0);
        code += `${bracketed(long ? 'ss' : 's')}${places > 0 ? `.${'0'.repeat(places)}` : ''}`;
        break;
      }
      case 'number:am-pm':
        code += 'AM/PM';
        break;
      case 'number:boolean':
        return undefined;
    }
  }
  const color = elementsOf(style)
    .find(part => part.name === 'style:text-properties')
    ?.attributes['fo:color']?.toLowerCase();
  return color && COLOR_NAMES[color] ? `[${COLOR_NAMES[color]}]${code}` : code;
};

const conditionSign = (condition: string | undefined): 'positive' | 'negative' | undefined => {
  const compact = condition?.replace(/\s/g, '');
  if (compact === 'value()>=0' || compact === 'value()>0') return 'positive';
  if (compact === 'value()<0' || compact === 'value()<=0') return 'negative';
  return undefined;
};

export const isDateDataStyle = (style: XmlElement | undefined): boolean =>
  style !== undefined && isDateStyle(style);

export const dataStyleFormat = (
  style: XmlElement,
  find: (name: string) => XmlElement | undefined
): string | undefined => {
  const main = sectionOf(style);
  if (main === undefined) return undefined;
  const mapped: { positive?: string; negative?: string } = {};
  for (const map of elementsOf(style)) {
    if (map.name !== 'style:map') continue;
    const sign = conditionSign(map.attributes['style:condition']);
    const target = find(map.attributes['style:apply-style-name'] ?? '');
    const section = target && target !== style ? sectionOf(target) : undefined;
    if (sign && section !== undefined) mapped[sign] ??= section;
  }
  const sections =
    mapped.positive !== undefined && mapped.negative !== undefined
      ? [mapped.positive, mapped.negative, main]
      : mapped.positive !== undefined
        ? [mapped.positive, main]
        : mapped.negative !== undefined
          ? [main, mapped.negative]
          : [main];
  const code = sections.join(';');
  return code === '' || code === 'General' ? undefined : code;
};

type Token =
  | { kind: 'text'; text: string }
  | { kind: 'date'; token: string; elapsed?: boolean }
  | { kind: 'digits'; text: string }
  | { kind: 'percent' }
  | { kind: 'textContent' }
  | { kind: 'general' };

const DATE_TOKEN = /^(?:am\/pm|a\/p|y+|m+|d+|h+|s+)/i;
const DIGITS = /^(?:[0#?]+(?:[,.][0#?]*)*(?:[eE][-+][0#]+)?|[.,][0#?]+(?:[,.][0#?]*)*)/;

const firstSection = (code: string): string => {
  let quoted = false;
  for (let index = 0; index < code.length; index++) {
    const character = code[index];
    if (character === '"') quoted = !quoted;
    else if (!quoted && character === '\\') index += 1;
    else if (!quoted && character === ';') return code.slice(0, index);
  }
  return code;
};

const tokenize = (section: string): { tokens: Token[]; color?: string } | undefined => {
  const tokens: Token[] = [];
  let color: string | undefined;
  const text = (value: string) => {
    const last = tokens[tokens.length - 1];
    if (last?.kind === 'text') last.text += value;
    else if (value) tokens.push({ kind: 'text', text: value });
  };
  let index = 0;
  while (index < section.length) {
    const rest = section.slice(index);
    const character = section[index];
    if (character === '"') {
      const end = section.indexOf('"', index + 1);
      if (end < 0) return undefined;
      text(section.slice(index + 1, end));
      index = end + 1;
    } else if (character === '\\' || character === '_') {
      text(character === '_' ? ' ' : section.slice(index + 1, index + 2));
      index += 2;
    } else if (character === '*') {
      index += 2;
    } else if (character === '[') {
      const end = section.indexOf(']', index);
      if (end < 0) return undefined;
      const inside = section.slice(index + 1, end);
      const lower = inside.toLowerCase();
      if (/^(?:h+|m+|s+)$/.test(lower)) tokens.push({ kind: 'date', token: lower, elapsed: true });
      else if (inside.startsWith('$')) text(inside.slice(1).split('-')[0]);
      else if (COLOR_CODES[lower]) color = COLOR_CODES[lower];
      else return undefined;
      index = end + 1;
    } else if (/^general/i.test(rest)) {
      tokens.push({ kind: 'general' });
      index += 7;
    } else if (character === '@') {
      tokens.push({ kind: 'textContent' });
      index += 1;
    } else if (character === '%') {
      tokens.push({ kind: 'percent' });
      index += 1;
    } else if (DATE_TOKEN.test(rest)) {
      const token = (DATE_TOKEN.exec(rest) as RegExpExecArray)[0];
      tokens.push({ kind: 'date', token: token.toLowerCase() });
      index += token.length;
    } else if (DIGITS.test(rest)) {
      const digits = (DIGITS.exec(rest) as RegExpExecArray)[0];
      tokens.push({ kind: 'digits', text: digits });
      index += digits.length;
    } else if (/^[eEbBgG]/.test(character)) {
      return undefined;
    } else {
      text(character);
      index += 1;
    }
  }
  return { tokens, color };
};

const attributeList = (attributes: Record<string, string | number | undefined>): string =>
  Object.entries(attributes)
    .filter(([, value]) => value !== undefined)
    .map(([name, value]) => ` ${name}="${value}"`)
    .join('');

const textXml = (text: string): string => `<number:text>${escapeXml(text)}</number:text>`;

const digitsXml = (digits: string): string | undefined => {
  const [mantissa, exponent] = digits.split(/[eE][-+]/);
  const trimmed = mantissa.replace(/,+$/, '');
  const factor = mantissa.length - trimmed.length;
  const [integer, ...decimals] = trimmed.split('.');
  if (decimals.length > 1) return undefined;
  const fraction = decimals[0] ?? '';
  const attributes = {
    'number:decimal-places': fraction.replace(/,/g, '').length,
    'loext:min-decimal-places': undefined as number | undefined,
    'number:min-integer-digits': (integer.match(/0/g) ?? []).length,
  };
  const zeros = (fraction.match(/0/g) ?? []).length;
  if (zeros !== attributes['number:decimal-places']) attributes['loext:min-decimal-places'] = zeros;
  if (exponent !== undefined) {
    return `<number:scientific-number${attributeList({ ...attributes, 'number:min-exponent-digits': exponent.length })}/>`;
  }
  return `<number:number${attributeList({
    ...attributes,
    'number:grouping': integer.includes(',') ? 'true' : undefined,
    'number:display-factor': factor > 0 && factor <= 3 ? 1000 ** factor : undefined,
  })}/>`;
};

const dateTokenXml = (token: string, minutes: boolean): string => {
  if (token.includes('/')) return '<number:am-pm/>';
  const length = token.length;
  const long = (isLong: boolean) => (isLong ? ' number:style="long"' : '');
  switch (token[0]) {
    case 'y':
      return `<number:year${long(length > 2)}/>`;
    case 'm':
      if (minutes) return `<number:minutes${long(length > 1)}/>`;
      return length >= 3
        ? `<number:month${long(length > 3)} number:textual="true"/>`
        : `<number:month${long(length > 1)}/>`;
    case 'd':
      return length >= 3
        ? `<number:day-of-week${long(length > 3)}/>`
        : `<number:day${long(length > 1)}/>`;
    case 'h':
      return `<number:hours${long(length > 1)}/>`;
    default:
      return `<number:seconds${long(length > 1)}/>`;
  }
};

type DateToken = Extract<Token, { kind: 'date' }>;

const isMinute = (tokens: DateToken[], position: number): boolean => {
  const token = tokens[position];
  if (token.token[0] !== 'm') return false;
  if (token.elapsed) return true;
  return (
    token.token.length <= 2 &&
    (tokens[position - 1]?.token[0] === 'h' || tokens[position + 1]?.token[0] === 's')
  );
};

const dateStyleXml = (tokens: Token[], name: string, color: string): string => {
  const dateTokens = tokens.filter((token): token is DateToken => token.kind === 'date');
  const onlyTime = dateTokens.every(
    (token, position) =>
      'hs'.includes(token.token[0]) || token.token.includes('/') || isMinute(dateTokens, position)
  );
  let body = color;
  let elapsed = false;
  tokens.forEach((token, position) => {
    if (token.kind === 'text') {
      body += textXml(token.text);
    } else if (token.kind === 'date') {
      elapsed ||= token.elapsed === true;
      body += dateTokenXml(token.token, isMinute(dateTokens, dateTokens.indexOf(token)));
    } else if (token.kind === 'digits' && /^\.0+$/.test(token.text)) {
      const previous = tokens[position - 1];
      if (previous?.kind === 'date' && previous.token[0] === 's') {
        body = body.replace(
          /<number:seconds([^/]*)\/>$/,
          `<number:seconds$1 number:decimal-places="${token.text.length - 1}"/>`
        );
      }
    }
  });
  const element = onlyTime ? 'number:time-style' : 'number:date-style';
  return `<${element} style:name="${name}"${elapsed ? ' number:truncate-on-overflow="false"' : ''}>${body}</${element}>`;
};

const FRACTION = /^(?:([#0]+) +)?([?#0]+)\/([?#0]+|[1-9]\d*)$/;

const fractionXml = (section: string, name: string): string | undefined => {
  const match = FRACTION.exec(section.trim());
  if (!match) return undefined;
  const [, whole, numerator, denominator] = match;
  return `<number:number-style style:name="${name}"><number:fraction${attributeList({
    'number:min-integer-digits': whole === undefined ? undefined : (whole.match(/0/g) ?? []).length,
    'number:min-numerator-digits': numerator.length,
    'number:min-denominator-digits': /^\d+$/.test(denominator) ? undefined : denominator.length,
    'number:denominator-value': /^\d+$/.test(denominator) ? denominator : undefined,
  })}/></number:number-style>`;
};

export const formatToDataStyle = (code: string, name: string): string | undefined => {
  const section = firstSection(code);
  const fraction = fractionXml(section, name);
  if (fraction) return fraction;
  const parsed = tokenize(section);
  if (!parsed) return undefined;
  const { tokens } = parsed;
  const color = parsed.color ? `<style:text-properties fo:color="${parsed.color}"/>` : '';
  const has = (kind: Token['kind']) => tokens.some(token => token.kind === kind);
  if (has('date')) {
    return has('percent') || has('textContent') || has('general')
      ? undefined
      : dateStyleXml(tokens, name, color);
  }
  const numeric = tokens.filter(token => token.kind === 'digits' || token.kind === 'general');
  const textContent = has('textContent');
  if (textContent ? numeric.length > 0 || has('percent') : numeric.length !== 1) return undefined;
  if (tokens.length === 1 && numeric[0]?.kind === 'general' && !color) return undefined;
  const element = textContent
    ? 'number:text-style'
    : has('percent')
      ? 'number:percentage-style'
      : 'number:number-style';
  let body = color;
  for (const token of tokens) {
    if (token.kind === 'text') body += textXml(token.text);
    else if (token.kind === 'percent') body += textXml('%');
    else if (token.kind === 'textContent') body += '<number:text-content/>';
    else if (token.kind === 'general') body += '<number:number/>';
    else if (token.kind === 'digits') {
      const xml = digitsXml(token.text);
      if (!xml) return undefined;
      body += xml;
    }
  }
  return `<${element} style:name="${name}">${body.replace(/<\/number:text><number:text>/g, '')}</${element}>`;
};
