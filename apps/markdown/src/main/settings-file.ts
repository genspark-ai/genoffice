// Markdown's own settings file (<userData>/markdown-settings.json): the paper
// theme, the page size and the image host live in it side by side. Every
// change is a read-modify-write of the whole file, so the writers take turns:
// reading the image host may itself rewrite the file (an older plaintext key
// is moved to its encrypted form), and a theme saved in the same moment must
// neither be lost to that rewrite nor undo it.
import { readFile, readdir, unlink } from 'node:fs/promises'
import { basename, dirname, join } from 'node:path'
import { atomicWriteFile } from './atomic-write'

export type SettingsRecord = Record<string, unknown>

/** the file system as the settings file uses it; tests swap in one that fails on cue */
export interface SettingsFs {
  readFile(path: string): Promise<string>
  /** replaces the file as a whole, or leaves it as it was */
  writeFile(path: string, data: Buffer): Promise<void>
  readdir(path: string): Promise<string[]>
  unlink(path: string): Promise<void>
}

export const nodeSettingsFs: SettingsFs = {
  readFile: (path) => readFile(path, 'utf8'),
  writeFile: atomicWriteFile,
  readdir: (path) => readdir(path),
  unlink: (path) => unlink(path),
}

export interface SettingsFile {
  /** the file as an object; empty when there is none or it does not parse */
  read(): Promise<SettingsRecord>
  write(file: SettingsRecord): Promise<void>
  /** One task at a time: whatever reads, changes and writes the file runs in here. */
  exclusive<T>(task: () => Promise<T>): Promise<T>
  /** set one top-level key, in turn with the other writers */
  set(key: string, value: unknown): Promise<void>
  /**
   * Remove what interrupted writes of the file left beside it. A write goes
   * through a temporary sibling, and one that was cut short keeps a full copy
   * of the file as it was then. Call it inside `exclusive`, where no write is
   * under way and every such sibling is stale.
   */
  sweepLeftovers(): Promise<void>
}

const isRecord = (value: unknown): value is SettingsRecord =>
  typeof value === 'object' && value !== null && !Array.isArray(value)

export function createSettingsFile(
  path: () => string,
  fs: SettingsFs = nodeSettingsFs,
): SettingsFile {
  let turn: Promise<unknown> = Promise.resolve()
  const exclusive = <T>(task: () => Promise<T>): Promise<T> => {
    const run = turn.then(task, task)
    turn = run.catch(() => {})
    return run
  }
  const read = async (): Promise<SettingsRecord> => {
    try {
      const parsed: unknown = JSON.parse(await fs.readFile(path()))
      return isRecord(parsed) ? parsed : {}
    } catch {
      return {}
    }
  }
  const write = (file: SettingsRecord): Promise<void> =>
    fs.writeFile(path(), Buffer.from(JSON.stringify(file, null, 2)))
  return {
    read,
    write,
    exclusive,
    set: (key, value) => exclusive(async () => write({ ...(await read()), [key]: value })),
    async sweepLeftovers() {
      const file = path()
      const name = basename(file).replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
      // the atomic writer's staging file (random suffix) and its rescue copy
      const leftover = new RegExp(`^${name}\\.(?:[0-9a-f]{12}|unsaved)\\.tmp$`)
      try {
        for (const entry of await fs.readdir(dirname(file))) {
          if (leftover.test(entry)) await fs.unlink(join(dirname(file), entry)).catch(() => {})
        }
      } catch {
        // nothing to list, nothing left behind
      }
    },
  }
}
