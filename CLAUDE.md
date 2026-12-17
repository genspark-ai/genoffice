# CLAUDE.md

Guidance for AI agents and human contributors working in this repo.

## Theming rules (mandatory)

The suite supports light / dark / system UI themes. The switching mechanism is a
`data-theme` attribute on `<html>` plus CSS custom properties defined once in
`packages/ui/src/tokens.css` (light defaults in `:root`, overrides in
`[data-theme='dark']`, and a `prefers-color-scheme` media-query fallback for
system mode).

1. **UI chrome colors must use semantic tokens.** Never write raw `#hex` /
   `rgb()` in renderer CSS rules or chrome-related inline styles — reference
   `var(--surface)`, `var(--text)`, `var(--hover)`, etc. from
   `packages/ui/src/tokens.css`. Raw values are allowed only on custom-property
   definition lines (`--x: #...;` — token, accent, or app-scoped variable
   definitions). CI enforces this for new/changed renderer CSS lines
   (`tools/check-theme-colors.mjs`).
2. **Every new token gets both values.** Adding a token means adding it to all
   three blocks in `tokens.css` (light, dark, system-dark fallback).
3. **Accent colors stay per-app.** Each app defines `--accent` /
   `--accent-dark` / `--accent-soft` (and its dark-adjusted values) in its own
   `styles.css`. Shared rules reference `var(--accent)` and inherit the app's
   brand color.
4. **Document content is never re-authored by the theme.** Page surfaces, cell
   fills, slide content, PDF page bitmaps, export/print stylesheets, chart
   palettes, highlight color maps, stamps, and WordArt presets are document
   data: they stay hardcoded, must not reference chrome tokens, and every
   save/export/print path must produce identical output in both themes. A
   Word/Excel-style _dark page_ (Sheets via Univer's `darkMode`, Docs via
   `apps/docs/src/renderer/editor/dark-page.ts`) is a display-time remap only:
   the authored color stays the real declaration, the remapped twin lives in
   a screen-only `--dk-*` / `.page-dark` layer, and print/export never see it.
5. **Canvas-drawn UI affordances go through a constants table.** Konva/canvas
   editing chrome (selection frames, guides, handles) reads from the app's
   canvas color table (e.g. `canvas-colors.ts`) keyed by the current theme —
   no inline hex in draw calls.

## Build gotchas

- Everything runs in the browser. The engines' Node built-ins (`fs`, `zlib`,
  `crypto`, `path`, `url`, `buffer`, …) resolve to the shims in
  `packages/host/src/node-shims` through the aliases in
  `@genoffice/host/vite-browser`; `fs` is an in-memory file system. A new
  built-in import needs a shim and an alias there, in the app's Vite and
  Vitest configs.
- Slides' `src/main` and `src/preload` run in the page, against the in-page
  Electron stand-in `apps/slides/src/browser/electron.ts`; import Electron
  APIs from there, never from `electron`, and mock that module in tests.
- The PDF editor (`apps/pdf`) runs in the page the same way, against
  `apps/pdf/src/browser/electron.ts`. Word shows it in a same-origin frame
  (`dist/pdf`, built by Docs' `vite-pdf-editor.ts`); the frame reaches the
  host through `@genoffice/host/frame`, and asks Word to close it or convert
  the PDF with the messages in `@genoffice/pdf/embed`.
- Opening, saving and exporting documents go through `getHost()` from
  `@genoffice/host` (never a hand-rolled download or file picker), so the
  Foundry host sees every save.
- No external network calls: a new `fetch`/`XMLHttpRequest`/`WebSocket`/
  `EventSource`/`sendBeacon` must be added to the allow-list in
  `tools/check-no-network.mjs` with a reason, and only for same-origin,
  `blob:` or `data:` URLs. Never widen the page CSPs.
- Several packages run Rust cores from `packages/core-wasm` (zip-gate,
  compound-file, ppt2pptx, odf2ooxml/hwp2docx package and XML reading,
  pdf2docx's text analysis, host's zlib/crypto shims; committed as
  `src/*.generated.ts`). After editing `packages/core-wasm/rust`, run
  `npm run build:core-wasm`; each package's differential tests compare the
  core with the TypeScript it replaced (kept in `tests/reference-*.ts`).
- The desktop app (`apps/desktop`) shows the editors' `dist` builds in
  Electron; they reach files only through `getHost()`, which there is the
  desktop host. Keep the editors free of Electron APIs. A new bridge call
  goes in `src/preload` and `src/main/index.ts`, checks the calling window
  (`caller()`), and writes only granted paths.
- `useI18n()`'s `t` is not referentially stable; never put it in a hook
  dependency array. Store the key and translate at render time.

## Docs commands (mandatory)

The Docs menu bar, ribbon and right-click menu run one set of commands, so an
action behaves the same wherever it is started.

1. **One id per action.** Register it in `apps/docs/src/shared/commands.ts`
   and give it a handler in `apps/docs/src/renderer/commands/menu-commands.ts`.
   What the handler needs from the app goes on `CommandHost`.
2. **Entry points run the command.** A ribbon or right-click control calls
   `runCommand(id, payload)` (or `<RbCommand cmd="…">`); it does not reach
   into the editor itself. CI enforces this for new and changed click
   handlers in `Ribbon.tsx`, `ribbon-*.tsx` and `ContextMenu.tsx`
   (`tools/check-docs-commands.mjs`).
3. **Not everything is a command.** Opening a control's own dropdown or dialog
   is UI state. A handler that is neither takes a
   `// command-exempt: <why>` comment on one of the three lines above it.

## UI strings (i18n)

- The UI is English only. Strings live in `i18n/<domain>/en.ts` (or an
  inline `defineStrings({ en: … })`), aggregated by `i18n/strings-<domain>.ts`.
  Add a key to `en.ts`; do not add other locales back.
