/**
 * Process-wide "no user is watching" flag, set once by the shell's
 * `--headless-export` entry before any editor module boots.
 *
 * The editor modules share one bundle inside the shell, so a single module
 * variable is enough. Everything that would steal focus or spawn UI after a
 * successful write (opening the exported PDF in a tab, revealing it in the
 * file manager) checks this first.
 */
let headless = false

export function setHeadlessMode(on: boolean): void {
  headless = on
}

export function isHeadlessMode(): boolean {
  return headless
}

const hiddenExports = new Set<number>()

/**
 * A hidden export window inside a running app (by webContents id): what it
 * writes goes to a path the app chose, so it is not asked where to save.
 */
export function setHiddenExport(wcId: number, on: boolean): void {
  if (on) hiddenExports.add(wcId)
  else hiddenExports.delete(wcId)
}

export function isHiddenExport(wcId: number): boolean {
  return hiddenExports.has(wcId)
}

const hiddenExportPaths = new Set<string>()

/**
 * The files of such a window (what it opens and what it writes): none of them
 * is a document the user opened or exported, so they stay out of the recent
 * list, the project index and the tab strip. Every path of a
 * `--headless-export` process counts.
 */
export function setHiddenExportPath(path: string, on: boolean): void {
  if (on) hiddenExportPaths.add(path)
  else hiddenExportPaths.delete(path)
}

export function isHiddenExportPath(path: string): boolean {
  return headless || hiddenExportPaths.has(path)
}
