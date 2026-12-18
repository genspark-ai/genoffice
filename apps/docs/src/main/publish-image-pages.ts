import { link, lstat, open, realpath, rename } from 'node:fs/promises'
import type { Stats } from 'node:fs'
import { join } from 'node:path'

export class ImageRollbackError extends Error {}

const sameFile = (a: Stats | undefined, b: Stats | undefined) =>
  a?.dev === b?.dev && a?.ino === b?.ino && a?.size === b?.size && a?.mtimeMs === b?.mtimeMs

// Never replace a file that appeared after the old destination was moved.
// FAT and some network volumes cannot link: exclusive open gives the same
// no-overwrite guarantee and lets us identify the file even on a partial copy.
async function installExclusive(src: string, dest: string, created?: (file: Stats) => void) {
  const source = await lstat(src)
  try {
    await link(src, dest)
    created?.(source)
    return
  } catch (error) {
    const code = (error as NodeJS.ErrnoException).code ?? ''
    if (
      !['EPERM', 'EACCES', 'EXDEV', 'ENOTSUP', 'EOPNOTSUPP', 'ENOSYS', 'EINVAL', 'EMLINK'].includes(
        code,
      )
    )
      throw error
  }
  const input = await open(src, 'r')
  try {
    const output = await open(dest, 'wx')
    try {
      const buf = Buffer.allocUnsafe(128 * 1024)
      for (;;) {
        const { bytesRead } = await input.read(buf, 0, buf.length)
        if (!bytesRead) break
        await output.writeFile(buf.subarray(0, bytesRead))
      }
    } finally {
      try {
        if (created) created(await output.stat())
      } finally {
        await output.close()
      }
    }
  } finally {
    await input.close()
  }
}

async function existingFile(path: string) {
  try {
    const file = await lstat(path)
    if (!file.isFile()) throw new Error(`Not a regular image file: ${path}`)
    return file
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code === 'ENOENT') return undefined
    throw error
  }
}

/** Staging and backups share the destination volume. A failed rename or a
 * closed tab restores the preceding files before releasing the directory. */
export async function publishImagePages(
  dir: string,
  stage: string,
  names: string[],
  signal: AbortSignal,
) {
  const path = await realpath(dir)
  const key = process.platform === 'win32' ? path.toLowerCase() : path
  const previous = publishers.get(key) ?? Promise.resolve()
  const commit = previous.catch(() => {}).then(() => publish(path, stage, names, signal))
  publishers.set(key, commit)
  try {
    await commit
  } finally {
    if (publishers.get(key) === commit) publishers.delete(key)
  }
}

const publishers = new Map<string, Promise<void>>()

async function publish(dir: string, stage: string, names: string[], signal: AbortSignal) {
  signal.throwIfAborted()
  const files = []
  for (const name of names) {
    const dest = join(dir, name)
    const src = join(stage, name)
    files.push({
      dest,
      src,
      original: await existingFile(dest),
      backup: join(stage, `${name}.previous`),
      backedUp: false,
      installed: undefined as Stats | undefined,
    })
  }
  try {
    for (const file of files) {
      signal.throwIfAborted()
      const current = await existingFile(file.dest)
      if (!sameFile(current, file.original)) throw new Error(`Image target changed: ${file.dest}`)
      if (current) {
        await rename(file.dest, file.backup)
        file.backedUp = true
        if (!sameFile(await lstat(file.backup), current))
          throw new Error(`Image target changed: ${file.dest}`)
      }
      await installExclusive(file.src, file.dest, (stat) => {
        file.installed = stat
      })
    }
    signal.throwIfAborted()
  } catch (error) {
    const failed = []
    for (const file of files.reverse()) {
      try {
        if (file.installed) {
          const current = await existingFile(file.dest)
          if (!sameFile(current, file.installed))
            throw new Error(`Image changed after publication: ${file.dest}`, { cause: error })
          const withdrawn = file.src + '.withdrawn'
          await rename(file.dest, withdrawn)
          if (!sameFile(await lstat(withdrawn), file.installed)) {
            await installExclusive(withdrawn, file.dest)
            throw new Error(`Image changed during rollback: ${file.dest}`, { cause: error })
          }
        }
        if (file.backedUp) {
          await installExclusive(file.backup, file.dest)
        }
      } catch (failure) {
        failed.push(String(failure))
      }
    }
    if (failed.length)
      throw new ImageRollbackError(
        `Could not restore image export. Backups retained in ${stage}: ${failed.join(', ')}`,
        { cause: error },
      )
    throw error
  }
}
