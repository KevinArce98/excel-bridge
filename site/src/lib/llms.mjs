import { loadPages, navGroups, orderedPages } from './docs.mjs';
import { DEFAULT_LANGUAGE, NPM, REPO, SITE, pageUrl } from './site.mjs';

const SUMMARY = {
  en: `> excel-bridge is a small, tree-shakeable TypeScript library that reads and writes .xlsx files in the browser and Node.js. Import only the class or function you need and your bundler ships only that part. One runtime dependency (fflate). ESM and CommonJS.`,
  es: `> excel-bridge es una biblioteca TypeScript pequeña y tree-shakeable que lee y escribe archivos .xlsx en el navegador y en Node.js. Importa solo la clase o función que necesitas y tu bundler incluye solo esa parte. Una dependencia en tiempo de ejecución (fflate). ESM y CommonJS.`,
};

const FACTS = {
  en: [
    'Install with `npm install excel-bridge` (also pnpm, yarn and bun). Import from the package root: `import { ExcelWriter, ExcelReader } from "excel-bridge"`.',
    'Writers return a plain `Uint8Array` in Node.js (not a `Buffer`) and a `Blob` in the browser.',
    'A string cell is always written as text, even when it starts with `=`. Write a formula as `{ formula: "SUM(A1:A3)" }`.',
    'Rows and columns are zero-based in every API. Style keys are `"row-col"`, for example `"0-0"` for A1.',
    'Optional features are helpers you import so the bundle only grows when you use them: `image()`, `note()`, `table()`, `sheetProtection()`, `workbookProtection()`, `sheetView()`, `pageSetup()`, `definedNames()`, `chart()`, `pivotTable()`, `threadedComment()`, `dataBar()`, `iconSet()` and `tableStyle()` for writing, and `readImages()`, `readNotes()`, `readTables()`, `readProtection()`, `readCharts()`, `readPivotTables()`, `readThreadedComments()` and `readFormatExtensions()` for reading those parts back.',
    'Other formats have their own functions: `parseXls` and `createXlsBuffer` for Excel 97-2003 `.xls`, `parseXlsb` and `createXlsbBuffer` for `.xlsb`, `parseOds` and `createOdsBuffer` for ODS. The readers return the same `ParsedWorkbook` as `parseExcel`. Each format covers fewer features than `.xlsx`: see the limits page.',
    '`Workbook` loads, edits and saves a file it can model, including inserting and deleting rows and columns. It drops charts, pivot tables, threaded comments, macros and the theme unless you pass its optional parts, for example `Workbook.fromBuffer(bytes, { charts: workbookCharts(), unknownParts: workbookUnknownParts() })`. `fillTemplate` and `patchWorkbook` edit a template and keep every part they do not touch, such as charts and pivot tables.',
    'Read the limits page before promising a feature: it lists what the library does not do and when another library fits better.',
  ],
  es: [
    'Se instala con `npm install excel-bridge` (también pnpm, yarn y bun). Se importa desde la raíz del paquete: `import { ExcelWriter, ExcelReader } from "excel-bridge"`.',
    'Los escritores devuelven un `Uint8Array` en Node.js (no un `Buffer`) y un `Blob` en el navegador.',
    'Una celda de texto siempre se escribe como texto, aunque empiece con `=`. Una fórmula se escribe como `{ formula: "SUM(A1:A3)" }`.',
    'Filas y columnas empiezan en cero en toda la API. Las claves de estilo son `"fila-columna"`, por ejemplo `"0-0"` para A1.',
    'Las funciones opcionales son helpers que importas, así el bundle solo crece cuando las usas: `image()`, `note()`, `table()`, `sheetProtection()`, `workbookProtection()`, `sheetView()`, `pageSetup()`, `definedNames()`, `chart()`, `pivotTable()`, `threadedComment()`, `dataBar()`, `iconSet()` y `tableStyle()` para escribir, y `readImages()`, `readNotes()`, `readTables()`, `readProtection()`, `readCharts()`, `readPivotTables()`, `readThreadedComments()` y `readFormatExtensions()` para volver a leer esas partes.',
    'Los demás formatos tienen sus propias funciones: `parseXls` y `createXlsBuffer` para `.xls` de Excel 97-2003, `parseXlsb` y `createXlsbBuffer` para `.xlsb`, `parseOds` y `createOdsBuffer` para ODS. Los lectores devuelven el mismo `ParsedWorkbook` que `parseExcel`. Cada formato cubre menos funciones que `.xlsx`: consulta la página de límites.',
    '`Workbook` carga, edita y guarda un archivo que puede modelar, incluso insertando y eliminando filas y columnas. Descarta los gráficos, las tablas dinámicas, los comentarios encadenados, las macros y el tema si no pasas sus partes opcionales, por ejemplo `Workbook.fromBuffer(bytes, { charts: workbookCharts(), unknownParts: workbookUnknownParts() })`. `fillTemplate` y `patchWorkbook` editan una plantilla y conservan todas las partes que no tocan, como gráficos y tablas dinámicas.',
    'Lee la página de límites antes de prometer una función: dice qué no hace la biblioteca y cuándo conviene otra.',
  ],
};

const HEADINGS = {
  en: { facts: 'Key facts', full: 'Full documentation', other: 'Optional' },
  es: { facts: 'Datos clave', full: 'Documentación completa', other: 'Opcional' },
};

const markdownPath = (lang, slug) =>
  `${SITE}/${lang === DEFAULT_LANGUAGE ? '' : `${lang}/`}${slug}.md`;

const fullTextPath = lang => `${SITE}/${lang === DEFAULT_LANGUAGE ? '' : `${lang}/`}llms-full.txt`;

const absoluteLinks = (markdown, base) =>
  markdown.replace(/\]\((?!https?:|mailto:|#)([^)\s]+)\)/g, (_, href) => {
    return `](${new URL(href, base).href})`;
  });

const docPages = lang => orderedPages(loadPages(), lang).filter(page => page.slug !== 'index');

export const llmsIndex = (lang = DEFAULT_LANGUAGE) => {
  const headings = HEADINGS[lang];
  const groups = navGroups(loadPages(), lang)
    .map(({ group, pages }) => {
      const links = pages
        .filter(page => page.slug !== 'index')
        .map(page => `- [${page.title}](${markdownPath(lang, page.slug)}): ${page.description}`);
      return links.length ? `## ${group}\n\n${links.join('\n')}` : '';
    })
    .filter(Boolean);
  const otherLanguage = lang === DEFAULT_LANGUAGE ? 'es' : DEFAULT_LANGUAGE;
  return [
    '# excel-bridge',
    SUMMARY[lang],
    `## ${headings.facts}\n\n${FACTS[lang].map(fact => `- ${fact}`).join('\n')}`,
    ...groups,
    `## ${headings.full}\n\n- [llms-full.txt](${fullTextPath(lang)}): ${
      lang === 'es'
        ? 'todas las páginas de la documentación en un solo archivo de texto.'
        : 'every documentation page in one text file.'
    }`,
    `## ${headings.other}\n\n- [${otherLanguage === 'es' ? 'Documentación en español' : 'English documentation'}](${SITE}/${
      otherLanguage === DEFAULT_LANGUAGE ? '' : `${otherLanguage}/`
    }llms.txt)\n- [npm](${NPM})\n- [GitHub](${REPO})`,
  ].join('\n\n') + '\n';
};

export const pageMarkdown = page =>
  `# ${page.title}\n\n> ${page.description}\n\nSource: ${pageUrl(page.lang, page.slug)}\n\n${absoluteLinks(
    page.body.replace(/^\s*#\s+[^\n]*\n/, '').trim(),
    pageUrl(page.lang, page.slug)
  )}\n`;

export const llmsFull = (lang = DEFAULT_LANGUAGE) =>
  [`# excel-bridge`, SUMMARY[lang], ...docPages(lang).map(pageMarkdown)].join('\n\n');

export const markdownPages = lang => docPages(lang);

export const textResponse = (body, type = 'text/plain') =>
  new Response(body, { headers: { 'Content-Type': `${type}; charset=utf-8` } });
