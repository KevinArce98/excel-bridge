const channel =
  process.env.SITE_CHANNEL || (process.env.WORKERS_CI_BRANCH === 'next' ? 'next' : 'stable');

export const CHANNEL = channel === 'next' ? 'next' : 'stable';
export const STABLE_SITE = 'https://excel-bridge.kevinarias.dev';
export const NEXT_SITE = 'https://next.excel-bridge.kevinarias.dev';
export const SITE = CHANNEL === 'next' ? NEXT_SITE : STABLE_SITE;
export const REPO = 'https://github.com/KevinArce98/excel-bridge';
export const NPM = 'https://www.npmjs.com/package/excel-bridge';
export const LIVE_VERSION = '2.1.0';
export const SOCIAL_IMAGE =
  'https://raw.githubusercontent.com/KevinArce98/excel-bridge/main/assets/og-image.png';
export const LANGUAGES = ['en', 'es'];
export const DEFAULT_LANGUAGE = 'en';

export const COPY = {
  en: {
    skip: 'Skip to content',
    docs: 'Docs',
    site: 'Site',
    weigh: 'Weigh',
    read: 'Read',
    pager: 'Previous and next',
    contents: 'Contents',
    onThisPage: 'On this page',
    previous: 'Previous',
    next: 'Next',
    copy: 'Copy',
    copied: 'Copied',
    editPage: 'Edit this page',
    updated: 'Updated',
    language: 'Language',
    langName: 'English',
    find: 'Find',
    findLabel: 'Search the docs',
    findPlaceholder: 'Search docs',
    findEmpty: 'No page matches',
    findHint: 'Type at least two letters',
    findOffline: 'Search runs on the built site. Run pnpm build, then pnpm preview.',
    theme: 'Theme',
    themeLight: 'Light',
    themeDark: 'Dark',
    themeSystem: 'System',
    notFound: 'Page not found',
    notFoundBody: 'Nothing is on the pan at this address. Start from the contents.',
    rcBanner: 'Release candidate docs for excel-bridge@next.',
    rcStable: 'Stable docs',
    callouts: {
      NOTE: 'Note',
      TIP: 'Tip',
      LIMIT: 'Limit',
      BREAKING: 'Breaking change',
      WARNING: 'Warning',
    },
    socialImageAlt: 'excel-bridge, the lightweight Excel toolkit for TypeScript',
    footerLicense:
      'MIT licence · Microsoft Excel is a trademark of Microsoft; this project is not affiliated with Microsoft.',
  },
  es: {
    skip: 'Saltar al contenido',
    docs: 'Docs',
    site: 'Sitio',
    weigh: 'Pesar',
    read: 'Leer',
    pager: 'Anterior y siguiente',
    contents: 'Contenido',
    onThisPage: 'En esta página',
    previous: 'Anterior',
    next: 'Siguiente',
    copy: 'Copiar',
    copied: 'Copiado',
    editPage: 'Editar esta página',
    updated: 'Actualizado',
    language: 'Idioma',
    langName: 'Español',
    find: 'Buscar',
    findLabel: 'Buscar en la documentación',
    findPlaceholder: 'Buscar en docs',
    findEmpty: 'Ninguna página coincide',
    findHint: 'Escribe al menos dos letras',
    findOffline:
      'La búsqueda funciona en el sitio compilado. Ejecuta pnpm build y luego pnpm preview.',
    theme: 'Tema',
    themeLight: 'Claro',
    themeDark: 'Oscuro',
    themeSystem: 'Sistema',
    notFound: 'Página no encontrada',
    notFoundBody: 'No hay nada en el plato en esta dirección. Empieza por el contenido.',
    rcBanner: 'Documentación de la versión candidata excel-bridge@next.',
    rcStable: 'Docs estables',
    callouts: {
      NOTE: 'Nota',
      TIP: 'Consejo',
      LIMIT: 'Límite',
      BREAKING: 'Cambio incompatible',
      WARNING: 'Aviso',
    },
    socialImageAlt: 'excel-bridge, el kit ligero de Excel para TypeScript',
    footerLicense:
      'Licencia MIT · Microsoft Excel es una marca de Microsoft; este proyecto no está afiliado a Microsoft.',
  },
};

export const pagePath = (lang, slug) =>
  `/${lang === DEFAULT_LANGUAGE ? '' : `${lang}/`}${slug === 'index' ? '' : `${slug}/`}`;

export const pageUrl = (lang, slug) => `${SITE}${pagePath(lang, slug)}`;
