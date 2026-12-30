/// Electron 43 pins file dialogs without an explicit `defaultPath` to the
/// user's Downloads folder and no longer lets the OS restore the last-used
/// directory between invocations (electron/electron#49868). These wrappers
/// restore the pre-43 behavior the way the Electron breaking-changes guide
/// recommends: remember the directory of the last confirmed pick and thread
/// it into the next dialog's `defaultPath`.
import { accessSync, constants } from 'node:fs'
import { basename, dirname, join } from 'node:path'

import type {
  BrowserWindow,
  Dialog,
  OpenDialogOptions,
  OpenDialogReturnValue,
  SaveDialogOptions,
  SaveDialogReturnValue,
} from 'electron'

// Keyed by the dialog module so tests with fake dialogs stay isolated. Each
// app bundles its own copy of this module, so the memory is scoped per
// editor — close enough to the per-app directory tracking the OS did before.
const lastUsedDirectoryByDialog = new WeakMap<Dialog, string>()

function withRememberedDirectory<T extends OpenDialogOptions | SaveDialogOptions>(
  dialog: Dialog,
  options: T,
  fallbackDir?: string | (() => string),
): T {
  // No pick confirmed yet this session: anchor in the caller's fallback (the
  // configurable default save folder) instead of Electron's Downloads pin.
  if (options.defaultPath !== undefined && basename(options.defaultPath) !== options.defaultPath) {
    return options
  }
  let lastDir = lastUsedDirectoryByDialog.get(dialog)
  if (!lastDir) {
    try {
      lastDir = typeof fallbackDir === 'function' ? fallbackDir() : fallbackDir
    } catch {
      // This is only a dialog suggestion. An unavailable default folder must
      // not prevent the user from picking another location explicitly.
    }
  }
  if (!lastDir) return options
  if (options.defaultPath === undefined) return { ...options, defaultPath: lastDir }
  // A bare file name is a Save As suggestion: anchor it in the remembered
  // directory instead of letting Electron relocate it to Downloads.
  if (basename(options.defaultPath) === options.defaultPath) {
    return { ...options, defaultPath: join(lastDir, options.defaultPath) }
  }
  return options
}

export async function showOpenDialogWithMemory(
  dialog: Dialog,
  parent: BrowserWindow | null | undefined,
  options: OpenDialogOptions,
  fallbackDir?: string,
): Promise<OpenDialogReturnValue> {
  const withDir = withRememberedDirectory(dialog, options, fallbackDir)
  const result = parent
    ? await dialog.showOpenDialog(parent, withDir)
    : await dialog.showOpenDialog(withDir)
  const picked = result.filePaths[0]
  if (!result.canceled && picked) {
    lastUsedDirectoryByDialog.set(
      dialog,
      options.properties?.includes('openDirectory') ? picked : dirname(picked),
    )
  }
  return result
}

/**
 * Save As suggestion for a document that was opened from `sourcePath`: the
 * same folder with the suggested name (Word parity — Save As starts where the
 * document lives, not in the last-used or default folder). Falls back to the
 * bare name, which `withRememberedDirectory` then anchors, when the document
 * has never been on disk.
 */
export function saveAsSuggestion(
  sourcePath: string | null | undefined,
  defaultName: string,
): string {
  return sourcePath ? join(dirname(sourcePath), defaultName) : defaultName
}

function takesNewFiles(dir: string): boolean {
  try {
    accessSync(dir, constants.W_OK)
    return true
  } catch (error) {
    // a folder that is not there yet is left to the caller
    return (error as NodeJS.ErrnoException).code === 'ENOENT'
  }
}

/**
 * A folder that takes no new file is no place to start a save in (Save As
 * after the document's own folder refused the write): the name moves to the
 * remembered or fallback folder, whichever takes one, or goes on alone.
 * Null when the suggested folder is fine. Windows reports every folder as
 * writable.
 */
function awayFromRefusingFolder(
  dialog: Dialog,
  options: SaveDialogOptions,
  fallbackDir?: string | (() => string),
): SaveDialogOptions | null {
  const path = options.defaultPath
  if (path === undefined || basename(path) === path || takesNewFiles(dirname(path))) return null
  let fallback: string | undefined
  try {
    fallback = typeof fallbackDir === 'function' ? fallbackDir() : fallbackDir
  } catch {
    fallback = undefined
  }
  const dir = [lastUsedDirectoryByDialog.get(dialog), fallback].find(
    (candidate) => candidate && takesNewFiles(candidate),
  )
  return { ...options, defaultPath: dir ? join(dir, basename(path)) : basename(path) }
}

export async function showSaveDialogWithMemory(
  dialog: Dialog,
  parent: BrowserWindow | null | undefined,
  options: SaveDialogOptions,
  fallbackDir?: string | (() => string),
): Promise<SaveDialogReturnValue> {
  const withDir =
    awayFromRefusingFolder(dialog, options, fallbackDir) ??
    withRememberedDirectory(dialog, options, fallbackDir)
  const result = parent
    ? await dialog.showSaveDialog(parent, withDir)
    : await dialog.showSaveDialog(withDir)
  if (!result.canceled && result.filePath) {
    lastUsedDirectoryByDialog.set(dialog, dirname(result.filePath))
  }
  return result
}
