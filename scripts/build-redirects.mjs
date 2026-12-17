import {
  existsSync,
  mkdirSync,
  readdirSync,
  readFileSync,
  rmSync,
  statSync,
  writeFileSync,
} from 'node:fs';
import { dirname, join, relative, sep } from 'node:path';
import { fileURLToPath } from 'node:url';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');
const sourceDir = join(root, 'site', 'content');
const outputDir = join(root, 'docs');
const SITE = 'https://excel-bridge.kevinarias.dev';
const OLD_BASE = '/excel-bridge';
const LANGUAGES = ['en', 'es'];
const DEFAULT_LANGUAGE = 'en';

const escapeHtml = text =>
  text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

const parseFrontMatter = (source, file) => {
  const match = /^---\n([\s\S]*?)\n---\n/.exec(source);
  if (!match) throw new Error(`${file}: missing front matter`);
  const meta = {};
  for (const line of match[1].split('\n')) {
    const entry = /^([A-Za-z]+):\s*(.*)$/.exec(line);
    if (!entry) throw new Error(`${file}: cannot read front matter line "${line}"`);
    meta[entry[1]] = entry[2].replace(/^"(.*)"$/, '$1');
  }
  if (meta.title === undefined) throw new Error(`${file}: front matter needs "title"`);
  return { meta, body: source.slice(match[0].length) };
};

const listMarkdown = dir =>
  readdirSync(dir).flatMap(name => {
    const path = join(dir, name);
    return statSync(path).isDirectory() ? listMarkdown(path) : name.endsWith('.md') ? [path] : [];
  });

const loadPages = () =>
  LANGUAGES.flatMap(lang => {
    const dir = join(sourceDir, lang);
    if (!existsSync(dir)) return [];
    return listMarkdown(dir).map(file => {
      const relativeFile = relative(root, file).split(sep).join('/');
      const { meta, body } = parseFrontMatter(readFileSync(file, 'utf8'), relativeFile);
      return {
        lang,
        slug: relative(dir, file).split(sep).join('/').replace(/\.md$/, ''),
        file: relativeFile,
        title: meta.title,
        body: meta.include ? readFileSync(join(root, meta.include), 'utf8') : body,
      };
    });
  });

const pagePath = (lang, slug) =>
  `${lang === DEFAULT_LANGUAGE ? '' : `${lang}/`}${slug === 'index' ? '' : `${slug}/`}`;

const redirectPage = ({ lang, title, target }) => `<!doctype html>
<html lang="${lang}">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width, initial-scale=1" />
<title>${escapeHtml(title)} | excel-bridge</title>
<link rel="canonical" href="${target}" />
<meta http-equiv="refresh" content="0; url=${target}" />
<script>location.replace(${JSON.stringify(target)} + location.hash);</script>
</head>
<body>
<p>excel-bridge moved to <a href="${target}">${target}</a>.</p>
</body>
</html>
`;

const notFoundPage = () => `<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width, initial-scale=1" />
<title>Moved | excel-bridge</title>
<meta name="robots" content="noindex" />
<script>
  const path = location.pathname.replace(/^\\${OLD_BASE}(?=\\/|$)/, '') || '/';
  location.replace(${JSON.stringify(SITE)} + path + location.search + location.hash);
</script>
</head>
<body>
<p>excel-bridge moved to <a href="${SITE}/">${SITE}/</a>.</p>
</body>
</html>
`;

const headingOutline = markdown =>
  markdown
    .replace(/^(```|~~~)[\s\S]*?^\1/gm, '')
    .split('\n')
    .flatMap(line => {
      const match = /^(#{1,6})\s/.exec(line);
      return match ? [match[1].length] : [];
    });

const headingParityProblems = pages =>
  pages
    .filter(page => page.lang === DEFAULT_LANGUAGE)
    .flatMap(source =>
      LANGUAGES.filter(lang => lang !== DEFAULT_LANGUAGE).flatMap(lang => {
        const translation = pages.find(entry => entry.lang === lang && entry.slug === source.slug);
        if (!translation) return [`${source.file}: no ${lang} translation`];
        const expected = headingOutline(source.body);
        const actual = headingOutline(translation.body);
        if (expected.join(',') === actual.join(',')) return [];
        const firstDifference = expected.findIndex((depth, index) => depth !== actual[index]);
        const position =
          firstDifference === -1 ? Math.min(expected.length, actual.length) : firstDifference;
        return [
          `${translation.file}: ${actual.length} headings, ${source.file}: ${expected.length}; they differ from heading ${position + 1} (h${actual[position] ?? '-'} against h${expected[position] ?? '-'})`,
        ];
      })
    );

const buildAll = pages => {
  const files = new Map();
  files.set('index.html', redirectPage({ lang: 'en', title: 'excel-bridge', target: `${SITE}/` }));
  for (const page of pages) {
    const path = pagePath(page.lang, page.slug);
    files.set(
      `${path}index.html`,
      redirectPage({ lang: page.lang, title: page.title, target: `${SITE}/${path}` })
    );
  }
  files.set('404.html', notFoundPage());
  files.set('robots.txt', 'User-agent: *\nAllow: /\n');
  return files;
};

const listFiles = dir =>
  existsSync(dir)
    ? readdirSync(dir).flatMap(name => {
        const path = join(dir, name);
        return statSync(path).isDirectory()
          ? listFiles(path)
          : [relative(outputDir, path).split(sep).join('/')];
      })
    : [];

const main = () => {
  const pages = loadPages();
  const files = buildAll(pages);
  if (process.argv.includes('--check')) {
    const parityProblems = headingParityProblems(pages);
    if (parityProblems.length) {
      console.error(
        `English and Spanish pages have different headings:\n  ${parityProblems.join('\n  ')}`
      );
      process.exit(1);
    }
    const stale = [...files].filter(([path, content]) => {
      const file = join(outputDir, path);
      return !existsSync(file) || readFileSync(file, 'utf8') !== content;
    });
    const extra = listFiles(outputDir).filter(path => !files.has(path));
    if (stale.length || extra.length) {
      console.error(
        `The redirect pages in docs/ are out of date:\n  ${[...stale.map(([path]) => path), ...extra.map(path => `${path} (not generated)`)].map(path => `docs/${path}`).join('\n  ')}\nRun: pnpm run docs:build`
      );
      process.exit(1);
    }
    console.log(
      `docs ok: ${files.size} redirect files match site/content; en and es headings match`
    );
    return;
  }
  rmSync(outputDir, { recursive: true, force: true });
  for (const [path, content] of files) {
    const file = join(outputDir, path);
    mkdirSync(dirname(file), { recursive: true });
    writeFileSync(file, content);
  }
  console.log(`docs built: ${files.size} redirect files to ${SITE}`);
};

main();
