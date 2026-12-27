import { createHash } from 'node:crypto'
import { existsSync } from 'node:fs'
import { readFile, rm, stat } from 'node:fs/promises'
import { join } from 'node:path'
import {
  BOARD_EXTENSION,
  LEGACY_BOARD_EXTENSION,
  MAX_BOARD_BYTES,
  type Board,
} from '../shared/board'
import { readBoard } from '../shared/read-board'

/**
 * Where the unsaved state of the board at `filePath` is kept between saves. The copy keeps
 * the name it had before .board, so one left by an earlier version is still found.
 */
export const recoveryPathFor = (dir: string, filePath: string): string =>
  join(
    dir,
    `${createHash('sha1').update(filePath).digest('hex').slice(0, 16)}.${LEGACY_BOARD_EXTENSION}`,
  )

export function fileNameOf(title: string, fallback: string): string {
  const plain = Array.from(title.trim())
    .map((character) => (character.charCodeAt(0) < 32 ? '_' : character))
    .join('')
  return plain.replace(/[<>:"/\\|?*]/g, '_') || fallback
}

/** A file in `folder` for a board that was never saved, clear of what is already there. */
export function draftPathIn(folder: string, name: string, at: Date): string {
  const pad = (value: number) => String(value).padStart(2, '0')
  const day = `${at.getFullYear()}${pad(at.getMonth() + 1)}${pad(at.getDate())}`
  const time = `${pad(at.getHours())}${pad(at.getMinutes())}${pad(at.getSeconds())}`
  const base = `${name}-${day}-${time}`
  for (let count = 1; ; count++) {
    const path = join(folder, `${count > 1 ? `${base}-${count}` : base}.${BOARD_EXTENSION}`)
    if (!existsSync(path)) return path
  }
}

/**
 * The copy left by a session that ended with unsaved changes, if it still says something
 * the file does not. One that cannot be read, or that matches the file, is removed.
 */
export async function readRecovery(
  copy: string,
  original: Board,
): Promise<{ board: Board; written: number } | undefined> {
  const details = await stat(copy).catch(() => undefined)
  if (!details) return
  try {
    if (!details.isFile() || details.size > MAX_BOARD_BYTES) throw new Error('not a board')
    const board = readBoard(JSON.parse(await readFile(copy, 'utf8')))
    if (JSON.stringify(board) !== JSON.stringify(original)) {
      return { board, written: details.mtimeMs }
    }
  } catch {
    // falls through to removal
  }
  await rm(copy, { force: true }).catch(() => {})
}
