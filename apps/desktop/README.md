# Desktop app

OfficeFoundry as an installable app for macOS, Windows and Linux: the Word,
Excel and PowerPoint builds (`apps/<app>/dist`) shown in Electron windows,
with the desktop host (`packages/host/src/desktop.ts`) in place of the browser
one.

## What the desktop adds

- **Real files.** Open and Save As use the system dialogs; Save writes back
  into the file you opened (atomically: a temporary file then a rename).
- **Opening from the OS.** Double-click, "Open with", drag onto the Dock icon,
  or `officefoundry Report.docx`. A file opens in the editor that reads it, and
  a second launch hands its files to the running app.
- **A start window** with new Word, Excel and PowerPoint documents, Open… and
  recent files. On macOS, a native menu bar (File ▸ New, Open, Open Recent).
- **One window per document.** Closing one with unsaved changes asks first.

## How it fits together

| Piece                                                    | File                                          |
| -------------------------------------------------------- | --------------------------------------------- |
| Main process: windows, dialogs, file access, menu        | `src/main/index.ts`                           |
| Which editor opens which file; write grants; atomic save | `src/main/files.ts`, `src/main/file-types.ts` |
| The `genoffice:` scheme the pages load from              | `src/main/assets.ts`                          |
| The bridge pages see as `window.genofficeDesktop`        | `src/preload/index.ts`                        |
| The start window                                         | `src/home/`                                   |
| Installers                                               | `electron-builder.cjs`                        |

Each editor is its own origin (`genoffice://docs`, `genoffice://sheets`,
`genoffice://slides`), so the pages' CSP `'self'` means only their own bundle,
exactly as in the browser.

**Security.** Windows are sandboxed with context isolation and no Node. The
main process answers a bridge call only from its own pages, and writes only
to a path that window opened or the user chose in a save dialog for it, so
a page cannot name an arbitrary file to overwrite. Every http(s) and ws(s)
request is cancelled at the session, Chromium's spellchecker download is off,
and there is no auto-update or telemetry: the app makes no network requests.
Web links open in the default browser.

## Running and packaging

```bash
npm run build            # the three editors, at the repository root
npm run desktop          # builds this shell and launches it
npm run dist:desktop     # an installer for this OS, in apps/desktop/release
```

Installers for all three systems come from the **Desktop installers** workflow
(Actions tab, or push a `v*` tag to attach them to a release). They are
unsigned unless signing secrets are set (see `.github/workflows/desktop.yml`):
they run, but Windows SmartScreen and macOS Gatekeeper warn first.

## Tests

- `npm test -w @genoffice/desktop`: routing, write grants, atomic saves, the
  scheme's path handling.
- `e2e/desktop-app.spec.ts`: the built app driven through Playwright's
  Electron support (open from the OS and save back, Save As, recent files,
  refused writes, no network). Needs `npm run build` and
  `npm run build -w @genoffice/desktop`; on Linux without a display, run it
  under `xvfb-run`.
