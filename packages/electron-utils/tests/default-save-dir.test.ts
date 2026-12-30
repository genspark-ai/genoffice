import fs, { accessSync, existsSync, mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'

import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'

import {
  configuredDefaultSaveDir,
  readDefaultSaveDirSetting,
  resolveDefaultSaveDir,
} from '../src/index'

vi.mock(import('node:fs'), async (importOriginal) => {
  const real = await importOriginal()
  return { ...real, accessSync: vi.fn(real.accessSync) }
})

let root: string

beforeEach(() => {
  root = mkdtempSync(join(tmpdir(), 'genoffice-default-dir-'))
})

afterEach(() => {
  vi.mocked(accessSync).mockReset()
  rmSync(root, { recursive: true, force: true })
})

describe('readDefaultSaveDirSetting', () => {
  const settingsPath = () => join(root, 'app-settings.json')

  it('returns the configured absolute path', () => {
    writeFileSync(settingsPath(), JSON.stringify({ defaultSaveDir: '/some/where' }))
    expect(readDefaultSaveDirSetting(settingsPath())).toBe('/some/where')
  })

  it('returns null when the file is missing, corrupt, or the key is absent', () => {
    expect(readDefaultSaveDirSetting(settingsPath())).toBeNull()
    writeFileSync(settingsPath(), 'not json')
    expect(readDefaultSaveDirSetting(settingsPath())).toBeNull()
    writeFileSync(settingsPath(), JSON.stringify({ language: 'en' }))
    expect(readDefaultSaveDirSetting(settingsPath())).toBeNull()
  })

  it('rejects non-string and relative values', () => {
    writeFileSync(settingsPath(), JSON.stringify({ defaultSaveDir: 42 }))
    expect(readDefaultSaveDirSetting(settingsPath())).toBeNull()
    writeFileSync(settingsPath(), JSON.stringify({ defaultSaveDir: 'relative/dir' }))
    expect(readDefaultSaveDirSetting(settingsPath())).toBeNull()
  })
})

describe('resolveDefaultSaveDir', () => {
  it('uses the configured folder when it is usable (creating it on demand)', () => {
    const configured = join(root, 'custom', 'nested')
    const resolved = resolveDefaultSaveDir(configured, join(root, 'fallback'))
    expect(resolved).toBe(configured)
    expect(existsSync(configured)).toBe(true)
  })

  it('creates and returns the fallback when nothing is configured', () => {
    const fallback = join(root, 'Documents', 'GenOffice')
    expect(resolveDefaultSaveDir(null, fallback)).toBe(fallback)
    expect(existsSync(fallback)).toBe(true)
  })

  it('degrades to the fallback when the configured folder is not writable', () => {
    const readOnly = join(root, 'read-only')
    mkdirSync(readOnly)
    // chmod cannot reliably deny a directory write on Windows or when running as root.
    vi.mocked(accessSync).mockImplementationOnce(() => {
      throw new Error('EACCES')
    })
    const fallback = join(root, 'fallback')
    expect(resolveDefaultSaveDir(readOnly, fallback)).toBe(fallback)
    expect(accessSync).toHaveBeenCalledWith(readOnly, fs.constants.W_OK)
    expect(accessSync).toHaveBeenCalledWith(fallback, fs.constants.W_OK)
    expect(existsSync(fallback)).toBe(true)
  })

  it('throws a descriptive error when the fallback itself is unusable', () => {
    const blocker = join(root, 'blocker')
    writeFileSync(blocker, 'x')
    expect(() => resolveDefaultSaveDir(null, blocker)).toThrow(/default save dir not usable/)
  })
})

describe('configuredDefaultSaveDir', () => {
  it('reads the setting from userData/app-settings.json and honors it', () => {
    const userData = join(root, 'userData')
    const documents = join(root, 'Documents')
    mkdirSync(userData, { recursive: true })
    const custom = join(root, 'my-files')
    writeFileSync(join(userData, 'app-settings.json'), JSON.stringify({ defaultSaveDir: custom }))
    const app = {
      getPath: (name: 'userData' | 'documents' | 'home') =>
        name === 'userData' ? userData : documents,
    }
    expect(configuredDefaultSaveDir(app)).toBe(custom)
  })

  it('uses the configured folder without looking up Documents', () => {
    const custom = join(root, 'my-files')
    writeFileSync(join(root, 'app-settings.json'), JSON.stringify({ defaultSaveDir: custom }))
    const app = {
      getPath(name: string) {
        if (name === 'userData') return root
        throw new Error('Unexpected path lookup: ' + name)
      },
    }

    expect(configuredDefaultSaveDir(app)).toBe(custom)
    expect(existsSync(custom)).toBe(true)
  })

  it('uses <home>/GenOffice when Electron cannot resolve Documents', () => {
    const home = join(root, 'home')
    const app = {
      getPath(name: string) {
        if (name === 'documents') throw new Error("Failed to get 'documents' path")
        return name === 'home' ? home : root
      },
    }

    const fallback = join(home, 'GenOffice')
    expect(configuredDefaultSaveDir(app)).toBe(fallback)
    expect(existsSync(fallback)).toBe(true)
  })

  it('falls back to <Documents>/GenOffice without a setting', () => {
    const userData = join(root, 'userData')
    const documents = join(root, 'Documents')
    mkdirSync(userData, { recursive: true })
    const app = {
      getPath: (name: 'userData' | 'documents' | 'home') =>
        name === 'userData' ? userData : documents,
    }
    expect(configuredDefaultSaveDir(app)).toBe(join(documents, 'GenOffice'))
    expect(existsSync(join(documents, 'GenOffice'))).toBe(true)
  })
})
