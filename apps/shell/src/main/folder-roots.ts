import { accessSync, constants, statSync } from 'node:fs'
import { access, mkdir, opendir } from 'node:fs/promises'
import { basename, dirname, isAbsolute, resolve } from 'node:path'
import { DEFAULT_SAVE_DIR_KEY } from '@genoffice/electron-utils'
import type { FolderRoot } from '../shared/home-api'

/** app-settings.json key: folders the user added to the home tree beside the default save folder */
export const FOLDER_ROOTS_KEY = 'folderRoots'

export function readExtraRoots(settings: Record<string, unknown>, defaultDir: string): string[] {
  const raw = settings[FOLDER_ROOTS_KEY]
  if (!Array.isArray(raw)) return []
  const seen = new Set([resolve(defaultDir)])
  const out: string[] = []
  for (const entry of raw) {
    if (typeof entry !== 'string' || !isAbsolute(entry)) continue
    const key = resolve(entry)
    if (seen.has(key)) continue
    seen.add(key)
    out.push(entry)
  }
  return out
}

/** the list with `path` appended, or null when it already is a root */
export function withExtraRoot(
  extras: readonly string[],
  defaultDir: string,
  path: string,
): string[] | null {
  const key = resolve(path)
  if (key === resolve(defaultDir) || extras.some((e) => resolve(e) === key)) return null
  return [...extras, path]
}

export function withoutExtraRoot(extras: readonly string[], path: string): string[] {
  const key = resolve(path)
  return extras.filter((e) => resolve(e) !== key)
}

/** an added folder is shown as it is: never created, read-only ones list but refuse edits */
export function describeExtraRoot(path: string): FolderRoot {
  let readable = false
  let usable = false
  try {
    readable = statSync(path).isDirectory()
    if (readable) {
      accessSync(path, constants.R_OK)
      accessSync(path, constants.W_OK)
      usable = true
    }
  } catch {
    // a missing, unplugged or unwritable folder keeps whatever was established above
  }
  return { path, name: basename(path) || path, usable, readable, removable: true }
}

async function createSaveRoot(path: string): Promise<void> {
  try {
    await mkdir(path)
  } catch (error) {
    const code = (error as NodeJS.ErrnoException).code
    if (code === 'EEXIST') return
    const parent = dirname(path)
    if (code !== 'ENOENT' || parent === path) throw error
    await createSaveRoot(parent)
    try {
      await mkdir(path)
    } catch (retryError) {
      if ((retryError as NodeJS.ErrnoException).code !== 'EEXIST') throw retryError
    }
  }
}

async function readFolderRoot(path: string, removable: boolean): Promise<FolderRoot> {
  const root = { path, name: basename(path) || path, usable: false, readable: false, removable }
  try {
    if (!removable) await createSaveRoot(path)
    const directory = await opendir(path)
    await directory.close()
    root.readable = true
    await access(path, constants.W_OK)
    root.usable = true
  } catch {
    // A missing or refused directory stays visible and can be replaced in settings.
  }
  return root
}

/** Folder consent may wait for a system dialog. Keep its I/O off Electron's main thread. */
export async function readHomeFolderRoots(
  settings: Record<string, unknown>,
  fallbackPath: string,
): Promise<FolderRoot[]> {
  const configured = settings[DEFAULT_SAVE_DIR_KEY]
  const preferred =
    typeof configured === 'string' &&
    isAbsolute(configured) &&
    resolve(configured) !== resolve(fallbackPath)
      ? await readFolderRoot(configured, false)
      : undefined
  const root = preferred?.usable ? preferred : await readFolderRoot(fallbackPath, false)
  const extras = await Promise.all(
    readExtraRoots(settings, root.path).map((path) => readFolderRoot(path, true)),
  )
  return [root, ...extras]
}
