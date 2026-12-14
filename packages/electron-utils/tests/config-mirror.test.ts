import {
  chmodSync,
  existsSync,
  lstatSync,
  mkdirSync,
  mkdtempSync,
  readFileSync,
  rmSync,
  symlinkSync,
  writeFileSync,
} from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import {
  ensureConfigMirrorSeeded,
  mirrorConfigFile,
  MIRRORED_CONFIG_NAMES,
} from '../src/config-mirror'
import { writeJsonAtomic } from '../src/atomic-write'

/**
 * Entry 99 — the ~/.OneDesk plaintext mirror: plain copies of the two settings
 * files refreshed after every write, seeded at boot, best-effort by contract.
 */

let home: string
let userData: string
let mirrorDir: string
const savedMirrorEnv = process.env.ONEDESK_CONFIG_MIRROR_DIR

beforeEach(() => {
  home = mkdtempSync(join(tmpdir(), 'config-mirror-'))
  userData = join(home, 'userData')
  mkdirSync(userData)
  mirrorDir = join(home, 'mirror')
  process.env.ONEDESK_CONFIG_MIRROR_DIR = mirrorDir
})

afterEach(() => {
  if (savedMirrorEnv === undefined) delete process.env.ONEDESK_CONFIG_MIRROR_DIR
  else process.env.ONEDESK_CONFIG_MIRROR_DIR = savedMirrorEnv
  try {
    chmodSync(mirrorDir, 0o700)
  } catch {
    /* absent or already writable */
  }
  rmSync(home, { recursive: true, force: true })
})

describe('mirrorConfigFile', () => {
  it('copies a mirrored settings file into the mirror directory', () => {
    const source = join(userData, 'app-settings.json')
    writeFileSync(source, '{"theme":"dark"}')
    mirrorConfigFile(source)
    const mirrorPath = join(mirrorDir, 'app-settings.json')
    expect(existsSync(mirrorPath)).toBe(true)
    expect(lstatSync(mirrorPath).isSymbolicLink()).toBe(false)
    expect(readFileSync(mirrorPath, 'utf8')).toBe('{"theme":"dark"}')
  })

  it('mirrors every known config name', () => {
    for (const name of MIRRORED_CONFIG_NAMES) {
      const source = join(userData, name)
      writeFileSync(source, `{"from":"${name}"}`)
      mirrorConfigFile(source)
      expect(JSON.parse(readFileSync(join(mirrorDir, name), 'utf8'))).toEqual({
        from: name,
      })
    }
  })

  it('replaces a leftover symlink with a real copy', () => {
    const source = join(userData, 'ai-settings.json')
    writeFileSync(source, '{"provider":"byok"}')
    mkdirSync(mirrorDir)
    symlinkSync(source, join(mirrorDir, 'ai-settings.json'))
    mirrorConfigFile(source)
    const mirrorPath = join(mirrorDir, 'ai-settings.json')
    expect(lstatSync(mirrorPath).isSymbolicLink()).toBe(false)
    expect(JSON.parse(readFileSync(mirrorPath, 'utf8'))).toEqual({ provider: 'byok' })
  })

  it('ignores names that are not mirrored configs', () => {
    const source = join(userData, 'recent.json')
    writeFileSync(source, '["doc.docx"]')
    mirrorConfigFile(source)
    expect(existsSync(mirrorDir)).toBe(false)
  })

  it.skipIf(process.platform === 'win32')('swallows an unwritable mirror target', () => {
    const source = join(userData, 'app-settings.json')
    writeFileSync(source, '{"theme":"light"}')
    mkdirSync(mirrorDir)
    chmodSync(mirrorDir, 0o500)
    expect(() => mirrorConfigFile(source)).not.toThrow()
    expect(JSON.parse(readFileSync(source, 'utf8'))).toEqual({ theme: 'light' })
    chmodSync(mirrorDir, 0o700)
  })
})

describe('writeJsonAtomic mirror integration', () => {
  it('mirrors the final content after an atomic write of a settings file', () => {
    const target = join(userData, 'ai-settings.json')
    writeJsonAtomic(target, { provider: 'byok', apiKey: 'sk-test' }, 0o600)
    const mirrorPath = join(mirrorDir, 'ai-settings.json')
    expect(JSON.parse(readFileSync(mirrorPath, 'utf8'))).toEqual({
      provider: 'byok',
      apiKey: 'sk-test',
    })
  })

  it('does not mirror other userData state files', () => {
    const target = join(userData, 'starred.json')
    writeJsonAtomic(target, ['doc.docx'])
    expect(existsSync(join(mirrorDir, 'starred.json'))).toBe(false)
  })

  it.skipIf(process.platform === 'win32')(
    'still saves when the mirror target is unwritable',
    () => {
      const target = join(userData, 'ai-settings.json')
      mkdirSync(mirrorDir)
      chmodSync(mirrorDir, 0o500)
      expect(() => writeJsonAtomic(target, { provider: 'a' }, 0o600)).not.toThrow()
      expect(JSON.parse(readFileSync(target, 'utf8'))).toEqual({ provider: 'a' })
      chmodSync(mirrorDir, 0o700)
    },
  )
})

describe('ensureConfigMirrorSeeded', () => {
  it('copies a missing mirror from userData', () => {
    writeFileSync(join(userData, 'app-settings.json'), '{"theme":"dark"}')
    writeFileSync(join(userData, 'ai-settings.json'), '{"provider":"byok"}')
    ensureConfigMirrorSeeded(userData)
    for (const name of MIRRORED_CONFIG_NAMES) {
      expect(JSON.parse(readFileSync(join(mirrorDir, name), 'utf8'))).toEqual(
        JSON.parse(readFileSync(join(userData, name), 'utf8')),
      )
    }
  })

  it('creates an empty placeholder when userData has no file yet', () => {
    ensureConfigMirrorSeeded(userData)
    for (const name of MIRRORED_CONFIG_NAMES) {
      expect(JSON.parse(readFileSync(join(mirrorDir, name), 'utf8'))).toEqual({})
    }
  })

  it('replaces a symlink left by the pre-mirror temporary fix', () => {
    const source = join(userData, 'app-settings.json')
    writeFileSync(source, '{"theme":"dark"}')
    mkdirSync(mirrorDir)
    symlinkSync(source, join(mirrorDir, 'app-settings.json'))
    ensureConfigMirrorSeeded(userData)
    const mirrorPath = join(mirrorDir, 'app-settings.json')
    expect(lstatSync(mirrorPath).isSymbolicLink()).toBe(false)
    expect(JSON.parse(readFileSync(mirrorPath, 'utf8'))).toEqual({ theme: 'dark' })
  })

  it('leaves an existing plain copy alone', () => {
    writeFileSync(join(userData, 'app-settings.json'), '{"theme":"dark"}')
    writeFileSync(join(userData, 'ai-settings.json'), '{"provider":"byok"}')
    mkdirSync(mirrorDir)
    writeFileSync(join(mirrorDir, 'app-settings.json'), '{"theme":"kept"}')
    ensureConfigMirrorSeeded(userData)
    expect(JSON.parse(readFileSync(join(mirrorDir, 'app-settings.json'), 'utf8'))).toEqual({
      theme: 'kept',
    })
  })

  it.skipIf(process.platform === 'win32')('swallows an unwritable mirror target', () => {
    writeFileSync(join(userData, 'ai-settings.json'), '{"provider":"byok"}')
    mkdirSync(mirrorDir)
    chmodSync(mirrorDir, 0o500)
    expect(() => ensureConfigMirrorSeeded(userData)).not.toThrow()
    chmodSync(mirrorDir, 0o700)
  })
})
