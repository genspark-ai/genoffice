import { readdirSync, readFileSync } from 'node:fs'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { INSTALL_FIRST_LAUNCH_EVENT } from '../src/main/analytics'

describe('PRIVACY.md analytics disclosure', () => {
  it('lists every event emitted by the shell and the apps it hosts', () => {
    const source = readFileSync(join(__dirname, '../src/main/index.ts'), 'utf8')
    const apps = join(__dirname, '../..')
    const appMain = readdirSync(apps)
      .flatMap((app) => {
        const dir = join(apps, app, 'src/main')
        try {
          return readdirSync(dir)
            .filter((file) => file.endsWith('.ts'))
            .map((file) => readFileSync(join(dir, file), 'utf8'))
        } catch {
          return []
        }
      })
      .join('\n')
    const privacy = readFileSync(join(__dirname, '../../../PRIVACY.md'), 'utf8')
    const emitted = new Set([
      ...[...source.matchAll(/\banalytics\.track\(\s*['"]([a-z][a-z0-9_]*)['"]/g)].map(
        (match) => match[1],
      ),
      ...[...appMain.matchAll(/\breportUsage\(\s*['"]([a-z][a-z0-9_]*)['"]/g)].map(
        (match) => match[1],
      ),
      INSTALL_FIRST_LAUNCH_EVENT,
    ])
    const documented = new Set(
      [...privacy.matchAll(/^- `([a-z][a-z0-9_]*)` —/gm)].map((match) => match[1]),
    )

    expect([...documented].sort()).toEqual([...emitted].sort())
  })
})
