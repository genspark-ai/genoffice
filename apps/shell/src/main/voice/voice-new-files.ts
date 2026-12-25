import { readdir, stat } from 'node:fs/promises'
import { basename, join, relative, sep } from 'node:path'

export interface NewFile {
  path: string
  name: string
  /** the folder it is in, from the root that was searched */
  folder: string
  sizeBytes: number
  at: number
}

export interface NewFiles {
  files: NewFile[]
  /** folders the system would not let be read: a root, or one inside it that just changed */
  denied: string[]
  /** folders inside a root that could not be looked into and show no change of their own */
  unread?: string[]
}

const MAX_DEPTH = 3
const MAX_FOLDERS = 4000
const MAX_LISTED = 12
const MAX_UNREAD = 5
const SKIPPED = new Set(['node_modules', 'Library'])

const denied = (error: unknown): boolean => {
  const code = (error as NodeJS.ErrnoException).code
  return code === 'EPERM' || code === 'EACCES'
}

function folderOf(root: string, dir: string): string {
  const inside = relative(root, dir)
  return [basename(root), ...(inside ? inside.split(sep) : [])].join('/')
}

/**
 * A file that appears changes the time of the folder it is in, so further down only folders
 * changed since then have their files looked at: the user's folders are searched without reading
 * every file. One saved over itself leaves its folder as it was, so the top two levels, where
 * saves and exports land, have every file looked at.
 */
async function scan(roots: string[], since: number): Promise<NewFiles> {
  const found: NewFile[] = []
  const closed: string[] = []
  const unread: string[] = []
  let seen = 0
  for (const root of roots) {
    const queue: Array<{ dir: string; depth: number }> = [{ dir: root, depth: 0 }]
    while (queue.length && seen < MAX_FOLDERS) {
      const { dir, depth } = queue.shift()!
      seen++
      let changed: number | undefined
      let entries
      try {
        changed = (await stat(dir)).mtimeMs
        entries = await readdir(dir, { withFileTypes: true })
      } catch (error) {
        // a library behind its own permission is closed inside an open root; one that keeps new
        // files further down shows no change itself
        if (denied(error)) {
          const fresh = dir === root || (changed !== undefined && changed >= since)
          ;(fresh ? closed : unread).push(folderOf(root, dir))
        }
        continue
      }
      for (const entry of entries) {
        if (entry.name.startsWith('.')) continue
        const path = join(dir, entry.name)
        if (entry.isDirectory()) {
          if (depth < MAX_DEPTH && !SKIPPED.has(entry.name))
            queue.push({ dir: path, depth: depth + 1 })
        } else if (entry.isFile() && (depth <= 1 || changed >= since)) {
          const info = await stat(path).catch(() => null)
          const at = info ? Math.max(info.mtimeMs, info.birthtimeMs) : 0
          if (info && at >= since) {
            found.push({
              path,
              name: entry.name,
              folder: folderOf(root, dir),
              sizeBytes: info.size,
              at,
            })
          }
        }
      }
    }
  }
  found.sort((a, b) => b.at - a.at)
  return { files: found.slice(0, MAX_LISTED), denied: closed, unread: unread.slice(0, MAX_UNREAD) }
}

/**
 * Files that appeared in these folders since `since`, newest first. With `expectedAfter`, one no
 * older than that is waited for up to `waitMs`: what another application was just told to make
 * may still be on its way, and a file still growing is not handed out.
 */
export async function newFiles(
  roots: string[],
  since: number,
  expectedAfter = 0,
  waitMs = 0,
  signal?: AbortSignal,
): Promise<NewFiles> {
  const until = Date.now() + waitMs
  for (;;) {
    signal?.throwIfAborted()
    const now = await scan(roots, since)
    const newest = now.files[0]
    const arrived = !expectedAfter || (newest !== undefined && newest.at >= expectedAfter)
    if (arrived || Date.now() >= until) {
      if (!newest || !arrived) return now
      await new Promise((resolve) => setTimeout(resolve, 250))
      const size = (await stat(newest.path).catch(() => null))?.size
      if (size === newest.sizeBytes && size > 0) return now
      if (Date.now() >= until) return now
      continue
    }
    await new Promise((resolve) => setTimeout(resolve, 300))
  }
}

const size = (bytes: number): string =>
  bytes < 1024 * 1024
    ? `${Math.max(1, Math.round(bytes / 1024))} KB`
    : `${(bytes / 1024 / 1024).toFixed(1)} MB`

const age = (ms: number): string =>
  ms < 90_000 ? `${Math.max(0, Math.round(ms / 1000))} s ago` : `${Math.round(ms / 60_000)} min ago`

export function describeNewFiles(found: NewFiles, now = Date.now(), expectedAfter = 0): string {
  const closed = found.denied.length
    ? `\n(GenOffice is not allowed to read ${found.denied.join(', ')}: the user allows it under Privacy & Security > Files and Folders, or > Photos for a photo library)`
    : ''
  const fresh = (file: NewFile): boolean => expectedAfter > 0 && file.at >= expectedAfter
  const missed = !found.files.length || (expectedAfter > 0 && !found.files.some(fresh))
  // said only when the search came up short: a file in there would not have been seen
  const unseen =
    missed && found.unread?.length
      ? `\n(Not looked into, GenOffice is not allowed to read them: ${found.unread.join(', ')})`
      : ''
  if (!found.files.length) return `No new file was found.${closed}${unseen}`
  // what was just done in the other application may have made nothing: older files must not pass for its result
  const head =
    expectedAfter && !found.files.some(fresh)
      ? 'Nothing appeared after what you just did in the other application, so it may not have worked: read its window and check. Older files:\n'
      : ''
  return (
    head +
    found.files
      .map(
        (file, index) =>
          `[${index + 1}] ${JSON.stringify(file.name)} in ${file.folder}, ${size(file.sizeBytes)}, ${age(now - file.at)}${fresh(file) ? ' (after what you just did)' : ''}`,
      )
      .join('\n') +
    closed +
    unseen
  )
}
