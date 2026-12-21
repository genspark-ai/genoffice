import { execFile } from 'node:child_process'
import { readFileSync, writeFileSync } from 'node:fs'
import { dirname, join } from 'node:path'

/** the names `tccutil` knows the two permissions by */
export type Grant = 'Accessibility' | 'ScreenCapture'

export interface GrantHost {
  /** the file that remembers which signature each permission was last asked for under */
  marks: string
  /** what macOS matches a grant against; null when it cannot be read */
  signature: () => Promise<string | null>
  /** forgets the entry of this application under one permission */
  reset: (grant: Grant) => Promise<void>
}

const readMarks = (path: string): Partial<Record<Grant, string>> => {
  try {
    const marks: unknown = JSON.parse(readFileSync(path, 'utf8'))
    return marks && typeof marks === 'object' ? marks : {}
  } catch {
    return {}
  }
}

/**
 * macOS grants by signature and lists by bundle id: the entry of a copy signed
 * otherwise shows switched on and allows nothing, and switching it off and on
 * keeps the old signature. So the first refusal a signature meets forgets the
 * entry, and the one asked for next is its own. A grant is read at launch, so
 * a refusal there is never a switch that was turned on in an earlier run.
 *
 * Resolves whether this signature had been asked in an earlier run already.
 */
export async function settleGrant(grant: Grant, host: GrantHost): Promise<boolean> {
  const signed = await host.signature().catch(() => null)
  if (!signed) return false
  const marks = readMarks(host.marks)
  if (marks[grant] === signed) return true
  try {
    await host.reset(grant)
    writeFileSync(host.marks, JSON.stringify({ ...marks, [grant]: signed }))
  } catch {
    // tried again in the next run
  }
  return false
}

const run = (file: string, args: string[]): Promise<string> =>
  new Promise((resolve, reject) =>
    execFile(file, args, { timeout: 5000 }, (error, out) => (error ? reject(error) : resolve(out))),
  )

/** The packaged macOS application at `execPath`, whose entries `tccutil` can forget. */
export function bundleGrants(execPath: string, marks: string): GrantHost {
  const contents = dirname(dirname(execPath))
  return {
    marks,
    signature: async () => {
      const out = await run('/usr/bin/codesign', ['-d', '-r-', dirname(contents)])
      return /^designated => (.+)$/m.exec(out)?.[1] ?? null
    },
    reset: async (grant) => {
      const id = (
        await run('/usr/bin/plutil', [
          '-extract',
          'CFBundleIdentifier',
          'raw',
          join(contents, 'Info.plist'),
        ])
      ).trim()
      if (!id) throw new Error('no bundle id')
      await run('/usr/bin/tccutil', ['reset', grant, id])
    },
  }
}
