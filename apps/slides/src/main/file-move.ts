import { statSync } from 'node:fs'
import { copyFile, rename, unlink } from 'node:fs/promises'
import { dirname, extname, join } from 'node:path'

/**
 * Where File > Rename… puts the deck: the same folder and the same extension,
 * typed or not. Null when the name is empty, names a folder, or carries the
 * extension of another kind of file.
 */
export function renamedDeckPath(from: string, name: string): string | null {
  const typed = name.trim()
  if (!typed || typed.startsWith('.') || /[\\/:*?"<>|\0]/.test(typed)) return null
  const ext = extname(from)
  const hasExt = !!ext && typed.toLowerCase().endsWith(ext.toLowerCase())
  const stem = hasExt ? typed.slice(0, typed.length - ext.length) : typed
  if (!stem.trim() || (!hasExt && /\.(pp[st]x?|pot[xm]?|pdf|docx?|xlsx?|key|odp)$/i.test(typed)))
    return null
  return join(dirname(from), stem + ext)
}

/** a move across volumes cannot be a rename: copy, then remove the original */
export async function moveFile(from: string, to: string): Promise<void> {
  try {
    await rename(from, to)
  } catch (err) {
    if ((err as NodeJS.ErrnoException).code !== 'EXDEV') throw err
    await copyFile(from, to)
    await unlink(from)
  }
}

/** whether two paths name one file on disk (a case-only rename on a case-insensitive volume) */
export function sameFile(a: string, b: string): boolean {
  try {
    const x = statSync(a)
    const y = statSync(b)
    return x.ino === y.ino && x.dev === y.dev
  } catch {
    return false
  }
}
