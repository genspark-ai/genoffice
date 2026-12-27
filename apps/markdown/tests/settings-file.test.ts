// @vitest-environment node
import { mkdtemp, readFile, readdir, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { createSettingsFile, nodeSettingsFs } from '../src/main/settings-file'

/**
 * Markdown's settings file holds the paper theme, the page size and the image
 * host together. Each change rewrites the whole file, so two changes made at
 * once must both be in it afterwards.
 */

let dir: string
let path: string

beforeEach(async () => {
  dir = await mkdtemp(join(tmpdir(), 'markdown-settings-'))
  path = join(dir, 'markdown-settings.json')
})

afterEach(async () => {
  await rm(dir, { recursive: true, force: true })
})

const onDisk = async () => JSON.parse(await readFile(path, 'utf8')) as Record<string, unknown>

describe('the settings file', () => {
  it('reads as empty when it is missing, is not JSON, or is not an object', async () => {
    const settings = createSettingsFile(() => path)
    expect(await settings.read()).toEqual({})
    await writeFile(path, '{ not json')
    expect(await settings.read()).toEqual({})
    await writeFile(path, '["a", "b"]')
    expect(await settings.read()).toEqual({})
  })

  it('sets one key and keeps the others', async () => {
    await writeFile(path, JSON.stringify({ markdownTheme: 'default', imageHost: { kind: 'smms' } }))
    const settings = createSettingsFile(() => path)
    await settings.set('markdownPageSize', 'a4')
    expect(await onDisk()).toEqual({
      markdownTheme: 'default',
      imageHost: { kind: 'smms' },
      markdownPageSize: 'a4',
    })
  })

  it('keeps both of two changes made at the same moment', async () => {
    // every read is slow: without taking turns, each writer would start from the
    // same old file and the last one would undo the other
    const settings = createSettingsFile(() => path, {
      ...nodeSettingsFs,
      readFile: async (file) => {
        await new Promise((resolve) => setTimeout(resolve, 10))
        return nodeSettingsFs.readFile(file)
      },
    })
    await Promise.all([
      settings.set('markdownTheme', 'newsprint'),
      settings.set('markdownPageSize', 'a4'),
      settings.set('other', 1),
    ])
    expect(await onDisk()).toEqual({
      markdownTheme: 'newsprint',
      markdownPageSize: 'a4',
      other: 1,
    })
  })

  it('goes on after a task that failed', async () => {
    const settings = createSettingsFile(() => path)
    await expect(
      settings.exclusive(async () => {
        throw new Error('task failed')
      }),
    ).rejects.toThrow('task failed')
    await settings.set('markdownTheme', 'default')
    expect(await onDisk()).toEqual({ markdownTheme: 'default' })
  })

  it('sweeps only what its own interrupted writes left behind', async () => {
    const stale = ['markdown-settings.json.0123456789ab.tmp', 'markdown-settings.json.unsaved.tmp']
    const kept = [
      'markdown-settings.json',
      'markdown-settings.json.bak',
      'markdown-settings.json.tmp',
      'markdown-settingsXjson.0123456789ab.tmp',
      'ai-settings.json.0123456789ab.tmp',
    ]
    for (const name of [...stale, ...kept]) await writeFile(join(dir, name), '{}')
    await createSettingsFile(() => path).sweepLeftovers()
    expect((await readdir(dir)).sort()).toEqual([...kept].sort())
  })

  it('has nothing to sweep where there is no folder yet', async () => {
    const settings = createSettingsFile(() => join(dir, 'missing', 'markdown-settings.json'))
    await expect(settings.sweepLeftovers()).resolves.toBeUndefined()
  })
})
