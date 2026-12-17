import { CHANNEL, SITE } from '../lib/site.mjs';

export function GET() {
  const body =
    CHANNEL === 'next'
      ? 'User-agent: *\nDisallow: /\n'
      : `User-agent: *\nAllow: /\nSitemap: ${SITE}/sitemap.xml\n`;
  return new Response(body, { headers: { 'Content-Type': 'text/plain; charset=utf-8' } });
}
