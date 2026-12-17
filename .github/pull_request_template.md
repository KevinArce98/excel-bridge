## What changes

## Why

## Checks

- [ ] The title follows [Conventional Commits](https://www.conventionalcommits.org/) (`fix:`, `feat:`, `docs:`, ...)
- [ ] `pnpm run lint`, `pnpm run format:check` and `pnpm run test:run` pass
- [ ] Tests cover the change
- [ ] Docs in `site/content/en` and `site/content/es` are updated (and `pnpm run docs:build` was run if a page was added, renamed or removed)
- [ ] Bundle size figures are updated if `pnpm run size:check` fails
- [ ] `UPGRADING.md` explains any change in behaviour
