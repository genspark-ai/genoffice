import {
  chmodSync,
  existsSync,
  mkdirSync,
  mkdtempSync,
  readFileSync,
  rmSync,
  writeFileSync,
} from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import {
  readAppSettings,
  writeAppSetting,
  writeAppSettings,
  writeAppSettingThen,
} from '../src/main/app-settings'

/**
 * userData/app-settings.json helpers (src/main/app-settings.ts): a flat JSON
 * object shared by the language preference and the first-run onboarding flag.
 */

let dir: string
let settingsPath: string
let mirrorDir: string
const savedMirrorEnv = process.env.ONEDESK_CONFIG_MIRROR_DIR

beforeEach(() => {
  dir = mkdtempSync(join(tmpdir(), 'app-settings-'))
  settingsPath = join(dir, 'app-settings.json')
  // entry 99: keep the mirror tests off the real ~/.OneDesk
  mirrorDir = mkdtempSync(join(tmpdir(), 'app-settings-mirror-'))
  process.env.ONEDESK_CONFIG_MIRROR_DIR = mirrorDir
})

afterEach(() => {
  if (savedMirrorEnv === undefined) delete process.env.ONEDESK_CONFIG_MIRROR_DIR
  else process.env.ONEDESK_CONFIG_MIRROR_DIR = savedMirrorEnv
  try {
    chmodSync(mirrorDir, 0o700)
  } catch {
    /* already writable or absent */
  }
  rmSync(mirrorDir, { recursive: true, force: true })
  rmSync(dir, { recursive: true, force: true })
})

describe('readAppSettings', () => {
  it('returns an empty object when the file does not exist', () => {
    expect(readAppSettings(settingsPath)).toEqual({})
  })

  it('returns an empty object for invalid JSON', () => {
    writeFileSync(settingsPath, 'not json')
    expect(readAppSettings(settingsPath)).toEqual({})
  })

  it('returns an empty object when the JSON root is not an object', () => {
    writeFileSync(settingsPath, '[1, 2]')
    expect(readAppSettings(settingsPath)).toEqual({})
    writeFileSync(settingsPath, '"zh"')
    expect(readAppSettings(settingsPath)).toEqual({})
  })

  it('parses a valid settings object', () => {
    writeFileSync(settingsPath, JSON.stringify({ language: 'zh', onboardingSeen: true }))
    expect(readAppSettings(settingsPath)).toEqual({ language: 'zh', onboardingSeen: true })
  })

  it('round-trips the document page theme preference (onedesk#1811)', () => {
    writeAppSetting(settingsPath, 'documentTheme', 'light')
    expect(readAppSettings(settingsPath).documentTheme).toBe('light')
    writeAppSetting(settingsPath, 'documentTheme', 'follow')
    expect(readAppSettings(settingsPath).documentTheme).toBe('follow')
  })
})

describe('writeAppSetting', () => {
  it('creates the file with the single key on first write', () => {
    writeAppSetting(settingsPath, 'onboardingSeen', true)
    expect(JSON.parse(readFileSync(settingsPath, 'utf8'))).toEqual({ onboardingSeen: true })
  })

  it('preserves unrelated existing keys', () => {
    writeFileSync(settingsPath, JSON.stringify({ language: 'ja' }))
    writeAppSetting(settingsPath, 'onboardingSeen', true)
    expect(JSON.parse(readFileSync(settingsPath, 'utf8'))).toEqual({
      language: 'ja',
      onboardingSeen: true,
    })
  })

  it('overwrites the value of an existing key', () => {
    writeFileSync(settingsPath, JSON.stringify({ language: 'ja' }))
    writeAppSetting(settingsPath, 'language', 'en')
    expect(JSON.parse(readFileSync(settingsPath, 'utf8'))).toEqual({ language: 'en' })
  })

  it('recovers from a corrupt file by rewriting it', () => {
    writeFileSync(settingsPath, '{broken')
    writeAppSetting(settingsPath, 'language', 'en')
    expect(JSON.parse(readFileSync(settingsPath, 'utf8'))).toEqual({ language: 'en' })
  })
})

describe('writeAppSettings', () => {
  it('persists several keys in one write', () => {
    writeFileSync(settingsPath, JSON.stringify({ language: 'en' }))
    writeAppSettings(settingsPath, { onboardingSeen: true, windowWidth: 1280 })
    expect(JSON.parse(readFileSync(settingsPath, 'utf8'))).toEqual({
      language: 'en',
      onboardingSeen: true,
      windowWidth: 1280,
    })
  })
})

describe('writeAppSettingThen', () => {
  it('applies the cached value once the write has landed', () => {
    const applied: string[] = []
    writeAppSettingThen(settingsPath, 'language', 'ja', (lang) => applied.push(lang))
    expect(applied).toEqual(['ja'])
    expect(JSON.parse(readFileSync(settingsPath, 'utf8'))).toEqual({ language: 'ja' })
  })

  it('leaves the cached value untouched when the settings file is unwritable', () => {
    // a directory where the file belongs: writeFileSync cannot create it
    mkdirSync(settingsPath)
    const applied: string[] = []
    expect(() =>
      writeAppSettingThen(settingsPath, 'language', 'ja', (lang) => applied.push(lang)),
    ).toThrow()
    // persistLang used to commit first, so the app ran a language that was never
    // stored and reverted on the next launch
    expect(applied).toEqual([])
  })
})

describe('plaintext mirror (entry 99)', () => {
  it('refreshes the mirror with the final content after a write', () => {
    writeFileSync(settingsPath, JSON.stringify({ language: 'en' }))
    writeAppSetting(settingsPath, 'theme', 'dark')
    const mirrorPath = join(mirrorDir, 'app-settings.json')
    expect(existsSync(mirrorPath)).toBe(true)
    expect(JSON.parse(readFileSync(mirrorPath, 'utf8'))).toEqual({
      language: 'en',
      theme: 'dark',
    })
  })

  it('keeps the main write alive when the mirror target is unwritable', () => {
    // read-only mirror directory: the copy fails, the settings save must not
    chmodSync(mirrorDir, 0o500)
    expect(() => writeAppSetting(settingsPath, 'language', 'en')).not.toThrow()
    expect(JSON.parse(readFileSync(settingsPath, 'utf8'))).toEqual({ language: 'en' })
  })
})
