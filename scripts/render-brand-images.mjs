import { mkdirSync, readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { chromium } from 'playwright';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');
const fontDir = join(root, 'site', 'node_modules', '@fontsource');
const outputDir = join(root, 'assets');

const font = (family, folder, file, weight) =>
  `@font-face{font-family:'${family}';font-weight:${weight};src:url('data:font/woff2;base64,${readFileSync(join(fontDir, folder, 'files', file)).toString('base64')}') format('woff2');}`;

const fonts = [
  font('Barlow', 'barlow', 'barlow-latin-600-normal.woff2', 600),
  font('Barlow', 'barlow', 'barlow-latin-700-normal.woff2', 700),
  font('Public Sans', 'public-sans', 'public-sans-latin-400-normal.woff2', 400),
  font('Public Sans', 'public-sans', 'public-sans-latin-500-normal.woff2', 500),
  font('JetBrains Mono', 'jetbrains-mono', 'jetbrains-mono-latin-500-normal.woff2', 500),
  font('JetBrains Mono', 'jetbrains-mono', 'jetbrains-mono-latin-800-normal.woff2', 800),
].join('');

const themes = {
  light: {
    bench: '#f4f5f3',
    panel: '#fbfbfa',
    steel: '#c9cdd1',
    ink: '#16191c',
    ink2: '#3a4046',
    ink3: '#5a6168',
    greenText: '#137539',
    plate: '#16191c',
    weightDark: '#9aa1a8',
    weightMid: '#d7dbde',
    weightLight: '#f1f2f3',
  },
  dark: {
    bench: '#121416',
    panel: '#191c1f',
    steel: '#343a40',
    ink: '#eceeed',
    ink2: '#c0c6cb',
    ink3: '#959ca3',
    greenText: '#4ade80',
    plate: '#2c3236',
    weightDark: '#5d646b',
    weightMid: '#a9b0b6',
    weightLight: '#d9dde0',
  },
};

const mark = theme =>
  `<svg class="mark" viewBox="0 0 32 32" aria-hidden="true"><rect width="32" height="32" rx="7" fill="${theme.plate}"/><rect x="11" y="10" width="10" height="9" rx="2" fill="#eef1ef"/><rect x="13.5" y="7.5" width="5" height="3" rx="1" fill="#b4bcc2"/><path d="M6 23h20" stroke="#b4bcc2" stroke-width="2" stroke-linecap="round"/><circle cx="25" cy="7" r="2.6" fill="#22c55e"/></svg>`;

const weight = (theme, kb, unit, us) => {
  const size = Math.cbrt(kb) * unit;
  return `<svg width="${size.toFixed(1)}" height="${(size * 1.08).toFixed(1)}" viewBox="0 0 100 108" aria-hidden="true"><rect x="29" y="0" width="42" height="21" rx="9" fill="${theme.weightLight}" stroke="${us ? theme.greenText : theme.weightDark}" stroke-width="${us ? 2 : 1.2}" vector-effect="non-scaling-stroke"/><rect x="37" y="19" width="26" height="11" fill="${theme.weightDark}"/><rect x="0" y="28" width="100" height="80" rx="7" fill="${theme.weightMid}" stroke="${us ? theme.greenText : theme.weightDark}" stroke-width="${us ? 2 : 1.2}" vector-effect="non-scaling-stroke"/><rect x="18" y="34" width="9" height="68" rx="4.5" fill="${theme.weightLight}" opacity="0.85"/></svg>`;
};

const baseCss = theme => `
${fonts}
*{box-sizing:border-box;margin:0;padding:0}
html,body{background:transparent}
body{font-family:'Public Sans',sans-serif;color:${theme.ink};-webkit-font-smoothing:antialiased}
.wordmark{display:flex;align-items:center;font-family:'JetBrains Mono',monospace;font-weight:800;letter-spacing:-0.03em;white-space:nowrap}
.wordmark .dash{color:${theme.ink3}}
.wordmark .bridge{color:${theme.greenText}}
.engraved{font-family:'Barlow',sans-serif;font-weight:600;letter-spacing:0.14em;text-transform:uppercase;color:${theme.ink3}}
.display{background:#101315;color:#eef1ef;border-radius:12px;box-shadow:inset 0 0 0 1px #2c3237;display:flex;flex-direction:column}
.lamp{display:flex;align-items:center;gap:8px;font-family:'Barlow',sans-serif;font-weight:600;letter-spacing:0.18em;text-transform:uppercase;color:#858d94}
.lamp i{width:10px;height:10px;border-radius:50%;background:#22c55e}
.reading{display:flex;align-items:baseline;justify-content:flex-end;font-family:'Barlow',sans-serif;line-height:0.86}
.reading b{font-weight:700;letter-spacing:-0.03em;font-feature-settings:'tnum' 1,'lnum' 1}
.reading span{font-weight:600;color:#b4bcc2}
.method{border-top:1px solid #2c3237;font-family:'Barlow',sans-serif;font-weight:600;letter-spacing:0.14em;text-transform:uppercase;color:#858d94}
.method code{font-family:'JetBrains Mono',monospace;font-weight:500;letter-spacing:0;text-transform:none;color:#b4bcc2}
.scale{height:9px;background:repeating-linear-gradient(90deg,${theme.steel} 0 1px,transparent 1px 40px) 0 0/100% 9px no-repeat,repeating-linear-gradient(90deg,${theme.steel} 0 1px,transparent 1px 8px) 0 4px/100% 5px no-repeat}
`;

const bannerHtml = theme => `<!doctype html><html><head><meta charset="utf-8"><style>
${baseCss(theme)}
.plate{position:relative;width:1200px;height:300px;background:${theme.bench};border:1px solid ${theme.steel};border-radius:16px;overflow:hidden}
.copy{position:absolute;left:64px;top:62px;width:640px}
.wordmark{gap:16px;font-size:56px}
.wordmark .mark{width:52px;height:52px}
.tagline{margin-top:22px;font-size:23px;line-height:1.4;font-weight:500;color:${theme.ink2}}
.facts{margin-top:18px;font-size:14px}
.display{position:absolute;right:56px;top:46px;width:372px;height:206px;padding:18px 24px 16px}
.lamp{font-size:11.5px}
.reading{margin-top:auto;gap:12px}
.reading b{font-size:112px}
.reading span{font-size:34px}
.method{margin-top:14px;padding-top:10px;font-size:11.5px}
.method code{font-size:12px}
.scale{position:absolute;left:64px;right:460px;bottom:30px}
</style></head><body><div class="plate">
<div class="copy">
<div class="wordmark">${mark(theme)}<span>excel<span class="dash">-</span><span class="bridge">bridge</span></span></div>
<p class="tagline">Read and write styled .xlsx in the browser and Node.</p>
<p class="facts engraved">No runtime dependencies · tree-shakeable · ESM + CJS · TypeScript</p>
</div>
<div class="display"><span class="lamp"><i></i>Stable</span><p class="reading"><b>15.2</b><span>KB</span></p><p class="method">min+gzip · <code>import { ExcelWriter }</code></p></div>
<div class="scale"></div>
</div></body></html>`;

const ogHtml = theme => `<!doctype html><html><head><meta charset="utf-8"><style>
${baseCss(theme)}
.plate{position:relative;width:1200px;height:630px;background:${theme.bench};overflow:hidden}
.copy{position:absolute;left:72px;top:64px;width:520px}
.wordmark{gap:14px;font-size:34px}
.wordmark .mark{width:38px;height:38px}
h1{margin-top:44px;font-family:'Barlow',sans-serif;font-weight:700;font-size:58px;line-height:1.02;letter-spacing:-0.014em}
.install{margin-top:34px;display:inline-flex;align-items:center;gap:12px;padding:14px 20px;border:1px solid ${theme.ink};border-radius:10px;background:${theme.panel};font-family:'JetBrains Mono',monospace;font-weight:500;font-size:24px}
.install span{color:${theme.ink3}}
.housing{position:absolute;right:64px;top:64px;width:500px;padding:20px;background:${theme.panel};border:1px solid ${theme.steel};border-radius:20px}
.display{height:250px;padding:22px 28px 18px}
.lamp{font-size:12px}
.reading{margin-top:auto;gap:14px}
.reading b{font-size:150px}
.reading span{font-size:44px}
.method{margin-top:16px;padding-top:12px;font-size:12px}
.method code{font-size:13px}
.weights{position:absolute;left:640px;right:64px;top:430px;height:110px;display:flex;align-items:flex-end;justify-content:space-around;border-bottom:1px solid ${theme.ink}}
.weight{display:flex;flex-direction:column;align-items:center}
.labels{position:absolute;left:640px;right:64px;top:560px;display:flex;justify-content:space-around}
.labels div{display:flex;flex-direction:column;align-items:center;gap:4px}
.labels .engraved{font-size:13px;color:${theme.ink}}
.labels .us{color:${theme.greenText}}
.labels b{font-family:'Barlow',sans-serif;font-weight:700;font-size:22px}
.scale{position:absolute;left:640px;right:64px;top:541px}
.foot{position:absolute;left:72px;bottom:56px;font-size:13px}
</style></head><body><div class="plate">
<div class="copy">
<div class="wordmark">${mark(theme)}<span>excel<span class="dash">-</span><span class="bridge">bridge</span></span></div>
<h1>Read and write styled .xlsx in the browser and Node.</h1>
<div class="install"><span>npm i</span>excel-bridge</div>
</div>
<div class="housing"><div class="display"><span class="lamp"><i></i>Stable</span><p class="reading"><b>15.2</b><span>KB</span></p><p class="method">min+gzip · <code>import { ExcelWriter }</code></p></div></div>
<div class="weights"><div class="weight">${weight(theme, 15.2, 15, true)}</div><div class="weight">${weight(theme, 95.8, 15)}</div><div class="weight">${weight(theme, 272.1, 15)}</div></div>
<div class="scale"></div>
<div class="labels"><div><span class="engraved us">excel-bridge</span><b>15.2 KB</b></div><div><span class="engraved">SheetJS</span><b>95.8 KB</b></div><div><span class="engraved">ExcelJS</span><b>272.1 KB</b></div></div>
<p class="foot engraved">Bundle weight to write an .xlsx · min+gzip · esbuild</p>
</div></body></html>`;

const images = [
  { file: 'banner-light.png', html: bannerHtml(themes.light), width: 1200, height: 300, scale: 2 },
  { file: 'banner-dark.png', html: bannerHtml(themes.dark), width: 1200, height: 300, scale: 2 },
  { file: 'og-image.png', html: ogHtml(themes.light), width: 1200, height: 630, scale: 1 },
];

mkdirSync(outputDir, { recursive: true });
const browser = await chromium.launch({ channel: 'chrome' });
for (const image of images) {
  const page = await browser.newPage({
    viewport: { width: image.width, height: image.height },
    deviceScaleFactor: image.scale,
  });
  await page.setContent(image.html, { waitUntil: 'load' });
  await page.evaluate('document.fonts.ready');
  await page.screenshot({ path: join(outputDir, image.file), omitBackground: true });
  await page.close();
  console.log(`wrote assets/${image.file}`);
}
await browser.close();
