import { markdownPages, pageMarkdown, textResponse } from '../../lib/llms.mjs';

export function getStaticPaths() {
  return markdownPages('es').map(page => ({ params: { slug: page.slug }, props: { page } }));
}

export function GET({ props }) {
  return textResponse(pageMarkdown(props.page), 'text/markdown');
}
