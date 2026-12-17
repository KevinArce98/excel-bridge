import { execFileSync } from 'node:child_process';
import { existsSync, readdirSync, readFileSync, statSync } from 'node:fs';
import { join, relative, resolve, sep } from 'node:path';
import { Marked } from 'marked';
import { COPY, LANGUAGES } from './site.mjs';

export const repoRoot = resolve(process.cwd(), '..');
const sourceDir = join(repoRoot, 'site', 'content');

export const escapeHtml = text =>
  String(text)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');

const slugify = text =>
  text
    .toLowerCase()
    .normalize('NFD')
    .replace(/[̀-ͯ]/g, '')
    .replace(/<[^>]+>/g, '')
    .replace(/[`*_]/g, '')
    .replace(/[^a-z0-9\s-]/g, '')
    .trim()
    .replace(/\s+/g, '-');

const TS_KEYWORDS = new Set(
  'import export from as const let var function return if else for of in while await async new class extends type interface typeof instanceof null undefined true false throw try catch default yield void readonly keyof satisfies enum declare'.split(
    ' '
  )
);

const SCRIPT_LANGUAGES = ['ts', 'typescript', 'js', 'javascript', 'mjs', 'tsx'];

export const tokenize = (code, lang) => {
  const pattern = SCRIPT_LANGUAGES.includes(lang)
    ? /(\/\/[^\n]*|\/\*[\s\S]*?\*\/)|(`(?:\\[\s\S]|[^`\\])*`|'(?:\\.|[^'\\\n])*'|"(?:\\.|[^"\\\n])*")|(\b\d[\d_]*(?:\.\d+)?\b)|([A-Za-z_$][\w$]*)|([^\sA-Za-z0-9_$]+|\s+)/g
    : lang === 'json'
      ? /()("(?:\\.|[^"\\\n])*")(?=\s*:)|()("(?:\\.|[^"\\\n])*")|(-?\b\d+(?:\.\d+)?\b)|(true|false|null)|([^\s"\d]+|\s+)/g
      : lang === 'bash' || lang === 'sh' || lang === 'shell'
        ? /(#[^\n]*)|('(?:[^'\n])*'|"(?:\\.|[^"\\\n])*")|(\s-{1,2}[A-Za-z][\w-]*)|([^\s'"#]+|\s+)/g
        : null;
  if (!pattern) return escapeHtml(code);

  let html = '';
  let match;
  if (SCRIPT_LANGUAGES.includes(lang)) {
    while ((match = pattern.exec(code))) {
      const [text, comment, string, number, word] = match;
      const safe = escapeHtml(text);
      if (comment) html += `<span class="tk-c">${safe}</span>`;
      else if (string) html += `<span class="tk-s">${safe}</span>`;
      else if (number) html += `<span class="tk-n">${safe}</span>`;
      else if (word && TS_KEYWORDS.has(word)) html += `<span class="tk-k">${safe}</span>`;
      else if (word && /^[A-Z]/.test(word)) html += `<span class="tk-t">${safe}</span>`;
      else html += safe;
    }
    return html;
  }
  if (lang === 'json') {
    while ((match = pattern.exec(code))) {
      const safe = escapeHtml(match[0]);
      if (match[2]) html += `<span class="tk-t">${safe}</span>`;
      else if (match[4]) html += `<span class="tk-s">${safe}</span>`;
      else if (match[5]) html += `<span class="tk-n">${safe}</span>`;
      else if (match[6]) html += `<span class="tk-k">${safe}</span>`;
      else html += safe;
    }
    return html;
  }
  let first = true;
  while ((match = pattern.exec(code))) {
    const [text, comment, string, flag] = match;
    const safe = escapeHtml(text);
    if (comment) html += `<span class="tk-c">${safe}</span>`;
    else if (string) html += `<span class="tk-s">${safe}</span>`;
    else if (flag) html += `<span class="tk-n">${safe}</span>`;
    else if (first && text.trim()) {
      html += `<span class="tk-k">${safe}</span>`;
      first = false;
    } else html += safe;
    if (text.includes('\n')) first = true;
  }
  return html;
};

const parseFrontMatter = (source, file) => {
  const match = /^---\n([\s\S]*?)\n---\n/.exec(source);
  if (!match) throw new Error(`${file}: missing front matter`);
  const meta = {};
  for (const line of match[1].split('\n')) {
    const entry = /^([A-Za-z]+):\s*(.*)$/.exec(line);
    if (!entry) throw new Error(`${file}: cannot read front matter line "${line}"`);
    meta[entry[1]] = entry[2].replace(/^"(.*)"$/, '$1');
  }
  for (const key of ['title', 'description', 'group', 'groupOrder', 'order']) {
    if (meta[key] === undefined) throw new Error(`${file}: front matter needs "${key}"`);
  }
  meta.groupOrder = Number(meta.groupOrder);
  meta.order = Number(meta.order);
  return { meta, body: source.slice(match[0].length) };
};

const listMarkdown = dir =>
  readdirSync(dir).flatMap(name => {
    const path = join(dir, name);
    return statSync(path).isDirectory() ? listMarkdown(path) : name.endsWith('.md') ? [path] : [];
  });

const gitOutput = args => {
  try {
    return execFileSync('git', args, {
      cwd: repoRoot,
      encoding: 'utf8',
      stdio: ['ignore', 'pipe', 'ignore'],
    }).trim();
  } catch {
    return '';
  }
};

const today = () => new Date().toISOString().slice(0, 10);

export const lastModified = files => {
  if (gitOutput(['status', '--porcelain', '--', ...files])) return today();
  return gitOutput(['log', '-1', '--format=%cs', '--', ...files]) || today();
};

let cache;

export const loadPages = () => {
  if (cache) return cache;
  cache = LANGUAGES.flatMap(lang => {
    const dir = join(sourceDir, lang);
    if (!existsSync(dir)) return [];
    return listMarkdown(dir).map(file => {
      const source = readFileSync(file, 'utf8');
      const relativeFile = relative(repoRoot, file).split(sep).join('/');
      const { meta, body } = parseFrontMatter(source, relativeFile);
      const slug = relative(dir, file).split(sep).join('/').replace(/\.md$/, '');
      const included = meta.include ? readFileSync(join(repoRoot, meta.include), 'utf8') : body;
      return {
        lang,
        slug,
        file: relativeFile,
        body: included,
        lastModified: lastModified([relativeFile, meta.include].filter(Boolean)),
        ...meta,
      };
    });
  });
  return cache;
};

const calloutKinds = ['NOTE', 'TIP', 'LIMIT', 'BREAKING', 'WARNING'];

export const renderMarkdown = (markdown, lang) => {
  const copy = COPY[lang];
  const headings = [];
  const usedIds = new Map();
  let lastHeading = copy.docs;
  const marked = new Marked({
    gfm: true,
    renderer: {
      heading({ tokens, depth }) {
        const text = this.parser.parseInline(tokens);
        const raw = tokens.map(token => token.raw ?? token.text ?? '').join('');
        const base = slugify(raw);
        const seen = usedIds.get(base) ?? 0;
        usedIds.set(base, seen + 1);
        const id = seen === 0 ? base : `${base}-${seen + 1}`;
        lastHeading = raw.replace(/[`*]/g, '');
        if (depth === 2 || depth === 3) headings.push({ depth, id, text: lastHeading });
        const anchor =
          depth > 1
            ? `<a class="anchor" href="#${id}" aria-label="${escapeHtml(lastHeading)}"><svg viewBox="0 0 16 16" aria-hidden="true"><path d="M6.5 9.5 9.5 6.5M7 4.5l1-1a2.5 2.5 0 0 1 3.5 3.5l-1 1M9 11.5l-1 1A2.5 2.5 0 0 1 4.5 9l1-1"/></svg></a>`
            : '';
        return `<h${depth} id="${id}">${text}${anchor}</h${depth}>\n`;
      },
      code({ text, lang: info }) {
        const [language = ''] = (info ?? '').split(/\s+/);
        const titleMatch = /title="([^"]*)"/.exec((info ?? '').replace(language, ''));
        const tabMatch = /tab="([^"]*)"/.exec(info ?? '');
        const title = titleMatch ? titleMatch[1] : '';
        const label = title || (language ? language.toUpperCase() : '');
        const body = tokenize(text.replace(/\n$/, ''), language);
        const tab = tabMatch ? ` data-tab="${escapeHtml(tabMatch[1])}"` : '';
        return `<figure class="code"${tab}><figcaption><span class="code-name">${escapeHtml(label)}</span><button type="button" class="copy" data-copy-label="${escapeHtml(copy.copy)}" data-copied="${escapeHtml(copy.copied)}">${escapeHtml(copy.copy)}</button></figcaption><pre tabindex="0"><code>${body}</code></pre></figure>\n`;
      },
      codespan({ text }) {
        const long = text.length > 28 ? ' class="long"' : '';
        return `<code${long}>${escapeHtml(text)}</code>`;
      },
      table(token) {
        const alignments = token.align.map(align => (align ? ` class="a-${align}"` : ''));
        const head = token.header
          .map(
            (cell, index) =>
              `<th scope="col"${alignments[index]}>${this.parser.parseInline(cell.tokens)}</th>`
          )
          .join('');
        const rows = token.rows
          .map(
            row =>
              `<tr>${row
                .map(
                  (cell, index) =>
                    `<td${alignments[index]} data-label="${escapeHtml(token.header[index].text)}">${this.parser.parseInline(cell.tokens)}</td>`
                )
                .join('')}</tr>`
          )
          .join('\n');
        return `<div class="table-scroll" role="region" tabindex="0" aria-label="${escapeHtml(lastHeading)}"><table><thead><tr>${head}</tr></thead><tbody>\n${rows}\n</tbody></table></div>\n`;
      },
      blockquote({ tokens }) {
        const first = tokens[0];
        const marker = first?.type === 'paragraph' ? /^\[!([A-Z]+)\]\s*/.exec(first.text) : null;
        if (marker && calloutKinds.includes(marker[1])) {
          const inline = first.tokens[0];
          if (inline && typeof inline.text === 'string')
            inline.text = inline.text.replace(/^\[!([A-Z]+)\]\s*/, '');
          const kind = marker[1].toLowerCase();
          return `<aside class="callout callout-${kind}"><p class="callout-name">${escapeHtml(copy.callouts[marker[1]])}</p>${this.parser.parse(tokens)}</aside>\n`;
        }
        return `<blockquote>${this.parser.parse(tokens)}</blockquote>\n`;
      },
      link({ href, title, tokens }) {
        const text = this.parser.parseInline(tokens);
        const external = /^https?:\/\//.test(href);
        const rel = external ? ' rel="noopener"' : '';
        const titleAttribute = title ? ` title="${escapeHtml(title)}"` : '';
        return `<a href="${escapeHtml(href)}"${titleAttribute}${rel}>${text}</a>`;
      },
    },
  });
  return { html: marked.parse(markdown), headings };
};

export const navGroups = (pages, lang) => {
  const own = pages.filter(page => page.lang === lang);
  const groups = [...new Map(own.map(page => [page.groupOrder, page.group])).entries()].sort(
    (a, b) => a[0] - b[0]
  );
  return groups.map(([groupOrder, group]) => ({
    group,
    pages: own.filter(page => page.groupOrder === groupOrder).sort((a, b) => a.order - b.order),
  }));
};

export const orderedPages = (pages, lang) =>
  pages
    .filter(page => page.lang === lang)
    .sort((a, b) => a.groupOrder - b.groupOrder || a.order - b.order);
