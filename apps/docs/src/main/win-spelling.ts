/**
 * Windows checks the languages it has a pack for itself, and the renderer's
 * word lookup only reaches the downloaded dictionaries; this asks Windows
 * through the desktop helper so both halves answer for a word.
 */
import { spawn, type ChildProcessWithoutNullStreams } from 'node:child_process'
import { existsSync } from 'node:fs'
import { join } from 'node:path'
import { createInterface } from 'node:readline'
import { languageWrites, type SystemVerdict } from '../shared/spell-verdict'

export type SpellHelperStart = () => ChildProcessWithoutNullStreams | null

const REPLY_TIMEOUT_MS = 1500
/** the helper's first reply also waits for its runtime to load */
const START_TIMEOUT_MS = 8000
const MOST_RESTARTS = 3

export function helperPath(resourcesPath: string, appPath: string): string | null {
  const file = 'desktop-sidecar.exe'
  const found = [join(resourcesPath, 'native', file), join(appPath, 'native', file)].find(
    existsSync,
  )
  return found ?? null
}

/** a word goes on one tab-separated line */
const sendable = (word: string): boolean => word.length > 0 && !/[\t\r\n]/.test(word)

export function createWindowsSpelling(
  start: SpellHelperStart,
  wait = { reply: REPLY_TIMEOUT_MS, start: START_TIMEOUT_MS },
) {
  let child: ChildProcessWithoutNullStreams | null = null
  let starts = 0
  let nextId = 1
  let answered = false
  const waiting = new Map<string, (fields: string[] | null) => void>()
  const checkedByWindows = new Map<string, string[]>()

  let silence: ReturnType<typeof setTimeout> | undefined

  const drop = (): void => {
    clearTimeout(silence)
    silence = undefined
    child = null
    checkedByWindows.clear()
    for (const done of waiting.values()) done(null)
    waiting.clear()
  }
  /**
   * The wait is for the next reply, not for each request: a long batch is answered line by
   * line. A helper that went silent is not asked again, or every lookup would wait for it.
   */
  const watch = (on: ChildProcessWithoutNullStreams, restart = false): void => {
    if (silence && !restart) return
    clearTimeout(silence)
    silence = undefined
    if (!waiting.size) return
    silence = setTimeout(
      () => {
        if (child === on) drop()
        on.kill()
      },
      answered ? wait.reply : wait.start,
    )
  }
  const running = (): ChildProcessWithoutNullStreams | null => {
    if (child || starts >= MOST_RESTARTS) return child
    starts += 1
    const made = start()
    if (!made) return null
    child = made
    answered = false
    made.on('error', () => child === made && drop())
    made.on('exit', () => child === made && drop())
    made.stdin.on('error', () => undefined)
    createInterface({ input: made.stdout }).on('line', (line) => {
      const [id, ...fields] = line.split('\t')
      const done = waiting.get(id)
      waiting.delete(id)
      answered = true
      if (child === made) watch(made, true)
      done?.(fields)
    })
    return child
  }
  const ask = (op: string, tags: string[], word = ''): Promise<string[] | null> => {
    const to = running()
    if (!to) return Promise.resolve(null)
    const id = String(nextId++)
    return new Promise((resolve) => {
      waiting.set(id, resolve)
      watch(to)
      to.stdin.write(`${id}\t${op}\t${tags.join(',')}\t${word}\n`)
    })
  }
  /** the active languages Windows checks itself; null when the helper cannot be asked */
  const systemLanguages = async (active: string[]): Promise<string[] | null> => {
    const key = active.join(',')
    const known = checkedByWindows.get(key)
    if (known) return known
    const reply = (await ask('langs', active))?.[0]?.split(',').filter(Boolean)
    if (reply) checkedByWindows.set(key, reply)
    return reply ?? null
  }

  return {
    /** null, whole or per word: Windows could not be asked, and the caller keeps its own lookup */
    async verdicts(active: string[], words: string[]): Promise<(SystemVerdict | null)[] | null> {
      const system = await systemLanguages(active)
      if (!system) return null
      const downloaded = active.filter((tag) => !system.includes(tag))
      return Promise.all(
        words.map(async (word) => {
          const others = downloaded.some((tag) => languageWrites(tag, word))
          const tags = sendable(word) ? system.filter((tag) => languageWrites(tag, word)) : []
          if (!tags.length) return { system: null, others }
          const reply = await ask('check', tags, word)
          // a check that failed in the helper comes back without a verdict
          const said = reply?.[0]
          return said === '1' || said === '0' ? { system: said === '1', others } : null
        }),
      )
    },
    async suggestions(active: string[], word: string): Promise<string[]> {
      const system = await systemLanguages(active)
      const tags = system && sendable(word) ? system.filter((tag) => languageWrites(tag, word)) : []
      return tags.length ? ((await ask('suggest', tags, word)) ?? []) : []
    },
    warm(active: string[]): void {
      void systemLanguages(active)
    },
    stop(): void {
      const was = child
      drop()
      starts = MOST_RESTARTS
      was?.kill()
    },
  }
}

export function spawnSpellHelper(path: string | null): ChildProcessWithoutNullStreams | null {
  if (!path) return null
  try {
    return spawn(path, ['spell'], { windowsHide: true })
  } catch {
    return null
  }
}
