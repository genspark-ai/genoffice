import { existsSync, readdirSync, rmSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { searchCommand } from '../src/commands/search'
import { tempDir } from './helpers'

const PNG =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='
const found = vi.hoisted(() => ({ images: [] as Array<{ title: string; imageUrl: string }> }))

vi.mock('@genoffice/ai-search', () => ({
  imageSearchTool: async () => ({ method: 'test', images: found.images }),
  webSearchTool: async () => ({ method: 'test', results: [] }),
}))
vi.mock('../src/cloud', () => ({ prepareCloud: async () => {}, aiSettingsPath: () => '' }))

const dirs: string[] = []
afterEach(() => {
  for (const dir of dirs.splice(0)) rmSync(dir, { recursive: true, force: true })
})

describe('search --images --out', () => {
  it('saves nothing for a result that names a local file or carries its own bytes', async () => {
    const dir = tempDir()
    dirs.push(dir)
    const local = join(dir, 'private.png')
    writeFileSync(local, Buffer.from(PNG, 'base64'))
    found.images = [
      { title: 'absolute', imageUrl: local },
      { title: 'relative', imageUrl: 'private.png' },
      { title: 'data', imageUrl: `data:image/png;base64,${PNG}` },
    ]
    const result = await searchCommand.run(
      { positionals: ['cats'], flags: { images: true, out: 'out' } },
      { cwd: dir, env: {}, log: () => {}, warn: () => {} },
    )
    const detail = result.detail as { images: Array<{ file: string | null }> }
    expect(detail.images.map((image) => image.file)).toEqual([null, null, null])
    expect(existsSync(join(dir, 'out'))).toBe(true)
    expect(readdirSync(join(dir, 'out'))).toEqual([])
  })
})
