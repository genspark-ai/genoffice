/**
 * File handling for the main process, kept free of Electron so it can be
 * tested on its own: which editor opens a file, which paths a window may
 * write, and how a document is read and written.
 */
import { constants } from 'node:fs'
import { access, readFile, rename, rm, writeFile } from 'node:fs/promises'
import { basename, dirname, extname, join } from 'node:path'
import { OPEN_EXTENSIONS, type OfficeApp } from './file-types'

export { OPEN_EXTENSIONS, type OfficeApp }

/** the editor that opens `path`, or null for a file none of them reads */
export function appForPath(path: string): OfficeApp | null {
  const ext = extname(path).slice(1).toLowerCase()
  for (const app of Object.keys(OPEN_EXTENSIONS) as OfficeApp[]) {
    if (OPEN_EXTENSIONS[app].includes(ext)) return app
  }
  return null
}

/** the document files among command-line arguments (Windows and Linux "open with") */
export function documentArgs(argv: readonly string[]): string[] {
  return argv.filter((arg) => !arg.startsWith('-') && appForPath(arg) !== null)
}

/**
 * The paths one window may write: those it opened, or that the user chose in
 * a save dialog for it. A renderer only ever names paths it was handed, so a
 * compromised page cannot write anywhere else.
 */
export class Grants {
  private readonly byWindow = new Map<number, Set<string>>()

  grant(window: number, path: string): void {
    let paths = this.byWindow.get(window)
    if (!paths) this.byWindow.set(window, (paths = new Set()))
    paths.add(path)
  }

  allows(window: number, path: string): boolean {
    return this.byWindow.get(window)?.has(path) ?? false
  }

  forget(window: number): void {
    this.byWindow.delete(window)
  }
}

export interface OpenedDocument {
  id: string
  name: string
  bytes: Uint8Array
  readOnly?: boolean
}

/** a document file as the host hands it to an editor */
export async function readDocument(path: string): Promise<OpenedDocument> {
  const bytes = new Uint8Array(await readFile(path))
  const writable = await access(path, constants.W_OK).then(
    () => true,
    () => false,
  )
  return { id: path, name: basename(path), bytes, ...(writable ? {} : { readOnly: true }) }
}

/**
 * Writes `bytes` to `path` without ever leaving a half-written file: the
 * bytes go to a temporary file beside it, which then replaces the original.
 */
export async function writeDocument(path: string, bytes: Uint8Array): Promise<void> {
  const temp = join(dirname(path), `.${basename(path)}.${process.pid}.${Date.now()}.tmp`)
  try {
    await writeFile(temp, bytes)
    await rename(temp, path)
  } catch (error) {
    await rm(temp, { force: true })
    throw error
  }
}

/** the save dialog's file-type filter for a file name */
export function filtersFor(name: string): { name: string; extensions: string[] }[] {
  const ext = extname(name).slice(1).toLowerCase()
  return ext ? [{ name: ext.toUpperCase(), extensions: [ext] }] : []
}

/** most recent first, without duplicates, at most `max` */
export function addRecent(list: readonly string[], path: string, max = 12): string[] {
  return [path, ...list.filter((p) => p !== path)].slice(0, max)
}
