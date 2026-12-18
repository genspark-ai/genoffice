/**
 * User Markdown themes (genspark-ai/genoffice#3170): CSS files the user puts in
 * `<userData>/markdown-themes/`, listed in the theme menu next to the built-in
 * ones. Only plain `.css` files directly in the folder count; a symlink, a
 * subfolder or an oversized file is skipped, so a theme can only ever be a
 * file the user placed there.
 */
import { lstat, open, readdir, readFile } from 'node:fs/promises'
import { join } from 'node:path'

import {
  userThemeFile,
  userThemeId,
  userThemeName,
  type UserMarkdownTheme,
  type UserMarkdownThemeInfo,
} from '../shared/markdown-theme'

export const USER_THEMES_DIR_NAME = 'markdown-themes'
/** a theme is a stylesheet, not a font or image store */
export const USER_THEME_MAX_BYTES = 512 * 1024
/** the menu lists at most this many */
export const USER_THEME_MAX_COUNT = 100
/** the name header is read from the start of the file only */
const NAME_PROBE_BYTES = 2048

async function readHead(path: string): Promise<string> {
  const handle = await open(path, 'r')
  try {
    const buffer = Buffer.alloc(NAME_PROBE_BYTES)
    const { bytesRead } = await handle.read(buffer, 0, NAME_PROBE_BYTES, 0)
    return buffer.subarray(0, bytesRead).toString('utf8')
  } finally {
    await handle.close()
  }
}

/** the file behind a theme id, when it is a plain, small enough file in `dir` */
async function themePath(dir: string, id: unknown): Promise<string | null> {
  const file = userThemeFile(id)
  if (!file) return null
  const path = join(dir, file)
  try {
    const stat = await lstat(path)
    return stat.isFile() && stat.size <= USER_THEME_MAX_BYTES ? path : null
  } catch {
    return null
  }
}

/** the user themes in `dir`, by name; [] when the folder is missing */
export async function listUserThemes(dir: string): Promise<UserMarkdownThemeInfo[]> {
  let entries: string[]
  try {
    entries = (await readdir(dir)).sort()
  } catch {
    return []
  }
  const themes: UserMarkdownThemeInfo[] = []
  for (const file of entries) {
    if (themes.length >= USER_THEME_MAX_COUNT) break
    const id = userThemeId(file)
    const path = await themePath(dir, id)
    if (!path) continue
    try {
      themes.push({ id, name: userThemeName(file, await readHead(path)) })
    } catch {
      // unreadable: leave it out of the menu
    }
  }
  return themes.sort((a, b) => a.name.localeCompare(b.name))
}

/** a user theme's CSS, or null when the id names no usable file in `dir` */
export async function readUserTheme(dir: string, id: unknown): Promise<string | null> {
  const path = await themePath(dir, id)
  if (!path) return null
  try {
    return await readFile(path, 'utf8')
  } catch {
    return null
  }
}

/** true when the theme's file is still there (a saved pick of a removed file falls back) */
export async function userThemeExists(dir: string, id: UserMarkdownTheme): Promise<boolean> {
  return (await themePath(dir, id)) !== null
}
