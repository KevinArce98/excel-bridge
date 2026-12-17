# Contributing to excel-bridge

Issues and pull requests are welcome. Everyone taking part follows the
[Code of Conduct](./CODE_OF_CONDUCT.md). Report security problems privately, as
[SECURITY.md](./SECURITY.md) explains, not in a public issue.

## Set up

You need Node.js `^20.19.0`, `^22.13.0` or `>=24` (`.nvmrc` pins 24) and pnpm, which
`packageManager` in `package.json` pins.

```bash
pnpm install
pnpm run build          # bundle ESM + CJS + types
pnpm run test:run       # run the test suite once
```

## Checks

CI runs these on every pull request and on every push to `main`. When a change touches only
documentation (`docs/`, `docs-src/`, `site/`, `assets/` or Markdown files), CI runs only the package checks,
which include the docs and size checks. Run the ones that touch your change before you open a pull
request.

```bash
pnpm run lint               # ESLint on src, tests, scripts and benchmarks
pnpm run format:check       # Prettier on the same files
pnpm run test:coverage      # the test suite with coverage thresholds
pnpm run test:browser       # the browser smoke test in Chromium (needs a Playwright Chromium)
pnpm run check:package      # publint and arethetypeswrong on the built package
pnpm run size:check         # the documented bundle sizes against the build
pnpm run smoke:pack         # install the packed tarball and run it on Node, Bun and Deno
pnpm run libreoffice:check  # convert a workbook with LibreOffice and read it back (needs soffice)
pnpm run channel:check      # the release channel markers in README and docs
pnpm run docs:build         # regenerate the redirect pages in docs/ from docs-src/
pnpm run docs:check         # fail if docs/ is out of date or en and es headings differ
pnpm run docs:examples      # type-check and run every example in docs-src/
```

`pnpm run lint` fails when the number of warnings grows. Fix a warning rather than raising the
limit.

To run the browser test locally, install Chromium once with `pnpm exec playwright install chromium`.

## Documentation

The documentation is written in `docs-src/en` and `docs-src/es`. The website in `site/` (Astro)
builds the landing page and every docs page from it and is served by Cloudflare Workers at
https://excel-bridge.kevinarias.dev (`main`) and https://next.excel-bridge.kevinarias.dev (`next`).
Change both languages in the same pull request: each Spanish page has the same headings, at the same
levels, as its English page.

To preview the site, install its dependencies once with `pnpm --dir site install`, then run
`pnpm run site:dev`. `pnpm run site:build` builds it with the search index. `pnpm run brand:images` redraws the README banner and the social image in `assets/` (it needs the site's dependencies and a local Chrome).

`docs/` only holds redirect pages that send the old GitHub Pages address to the new site. When you
add, rename or remove a docs page, run `pnpm run docs:build` and commit `docs/`.

A figure in the docs (a size, a time, a count) must come from a command you ran. Bundle sizes come
from `pnpm run size`, and `pnpm run size:check` fails when the docs disagree with the build.

## Commits and releases

Commits follow [Conventional Commits](https://www.conventionalcommits.org/). `fix:` publishes a
patch, `feat:` a minor version and a `BREAKING CHANGE:` footer a major version. semantic-release
publishes from `main` (stable) and `next` (release candidates on the `next` dist-tag) after CI
passes. See the [CHANGELOG](./CHANGELOG.md) for release notes and [UPGRADING.md](./UPGRADING.md) for
what to do about behaviour changes.
