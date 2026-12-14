import { copyFileSync, lstatSync, mkdirSync, unlinkSync, writeFileSync } from 'node:fs'
import { homedir, tmpdir } from 'node:os'
import { basename, join } from 'node:path'

/**
 * Entry 99 — the agent-friendly plaintext mirror of the two settings files
 * under ~/.OneDesk/: plain file copies (never links) that survive the
 * temp+rename atomic save every editor uses — a link at the mirror path
 * would be replaced by the first write, a copy is simply refreshed.
 *
 * Best-effort by contract: a mirror failure must never fail the settings
 * save it follows, so every entry point catches and logs only.
 */
export const MIRRORED_CONFIG_NAMES = ['app-settings.json', 'ai-settings.json'] as const

export type MirroredConfigName = (typeof MIRRORED_CONFIG_NAMES)[number]

const isMirroredName = (name: string): name is MirroredConfigName =>
  (MIRRORED_CONFIG_NAMES as readonly string[]).includes(name)

/**
 * The mirror home: ONEDESK_CONFIG_MIRROR_DIR when set (tests and unusual
 * home directories), a per-process scratch directory under vitest so unit
 * tests never clobber the real ~/.OneDesk, and ~/.OneDesk otherwise.
 */
export function homeConfigMirrorDir(): string {
  const override = process.env.ONEDESK_CONFIG_MIRROR_DIR
  if (override) return override
  if (process.env.VITEST) return join(tmpdir(), 'onedesk-config-mirror', String(process.pid))
  return join(homedir(), '.OneDesk')
}

function logFailure(what: string, error: unknown): void {
  const code = (error as NodeJS.ErrnoException)?.code
  console.warn(`[config-mirror] ${what}${code ? ` (${code})` : ''}`)
}

/**
 * Copy an existing file over the mirror path. The old entry is unlinked
 * first so a leftover symlink from the pre-mirror temporary fix becomes a
 * real copy instead of being written through.
 */
function plainCopy(sourcePath: string, mirrorPath: string): void {
  try {
    unlinkSync(mirrorPath)
  } catch {
    /* absent — nothing to replace */
  }
  copyFileSync(sourcePath, mirrorPath)
}

/**
 * Refresh the ~/.OneDesk mirror of a settings file after a successful write.
 * No-op for names that are not mirrored configs; never throws.
 */
export function mirrorConfigFile(sourcePath: string): void {
  const name = basename(sourcePath)
  if (!isMirroredName(name)) return
  try {
    const dir = homeConfigMirrorDir()
    mkdirSync(dir, { recursive: true })
    plainCopy(sourcePath, join(dir, name))
  } catch (error) {
    logFailure(`mirror of ${name} failed`, error)
  }
}

/**
 * Boot-time seed: make sure every mirrored name exists in the mirror
 * directory so an agent finds it on first read. A missing file is copied
 * from userData (or created empty when userData has none yet); a symlink is
 * replaced by a real copy; an existing plain copy is left alone. Never throws.
 */
export function ensureConfigMirrorSeeded(userDataDir: string): void {
  const dir = homeConfigMirrorDir()
  for (const name of MIRRORED_CONFIG_NAMES) {
    const mirrorPath = join(dir, name)
    try {
      let seeded = false
      try {
        seeded = !lstatSync(mirrorPath).isSymbolicLink()
      } catch {
        seeded = false
      }
      if (seeded) continue
      mkdirSync(dir, { recursive: true })
      const sourcePath = join(userDataDir, name)
      try {
        lstatSync(sourcePath)
        plainCopy(sourcePath, mirrorPath)
      } catch {
        // no userData file yet: an empty object is a readable placeholder
        // the next real save overwrites
        writeFileSync(mirrorPath, '{}\n', { encoding: 'utf8', mode: 0o600 })
      }
    } catch (error) {
      logFailure(`seed of ${name} failed`, error)
    }
  }
}
