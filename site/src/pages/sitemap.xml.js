import { DEFAULT_LANGUAGE, LANGUAGES, SITE, pageUrl } from '../lib/site.mjs';
import { lastModified, loadPages } from '../lib/docs.mjs';

export function GET() {
  const pages = loadPages();
  const entries = pages.map(page => {
    const translations = LANGUAGES.map(lang =>
      pages.find(entry => entry.lang === lang && entry.slug === page.slug)
    ).filter(Boolean);
    const defaultEntry = translations.find(entry => entry.lang === DEFAULT_LANGUAGE);
    const alternates = [
      ...translations.map(
        entry =>
          `<xhtml:link rel="alternate" hreflang="${entry.lang}" href="${pageUrl(entry.lang, entry.slug)}"/>`
      ),
      ...(defaultEntry
        ? [
            `<xhtml:link rel="alternate" hreflang="x-default" href="${pageUrl(defaultEntry.lang, defaultEntry.slug)}"/>`,
          ]
        : []),
    ].join('');
    return `<url><loc>${pageUrl(page.lang, page.slug)}</loc><lastmod>${page.lastModified}</lastmod>${alternates}</url>`;
  });
  const home = `<url><loc>${SITE}/</loc><lastmod>${lastModified(['site/src/pages/index.astro'])}</lastmod></url>`;
  const body = `<?xml version="1.0" encoding="UTF-8"?>\n<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9" xmlns:xhtml="http://www.w3.org/1999/xhtml">\n${[home, ...entries].join('\n')}\n</urlset>\n`;
  return new Response(body, { headers: { 'Content-Type': 'application/xml; charset=utf-8' } });
}
