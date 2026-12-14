/**
 * A render that fails part way leaves the output folder's earlier files as
 * they were: pages land under a partial name until every page is done.
 */
import { readdirSync, readFileSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { describe, expect, it, vi } from 'vitest'

import { tempDir, writeMinimalPdf } from './helpers'

vi.mock('../src/formats/slide-spec', async (original) => ({
  ...(await original<typeof import('../src/formats/slide-spec')>()),
  forEachRasterizedPage: async (
    _bytes: Uint8Array,
    _scale: number,
    onPage: (page: { index: number; png: Uint8Array; width: number; height: number }) => void,
  ) => {
    onPage({ index: 0, png: new Uint8Array([1, 2, 3]), width: 1, height: 1 })
    throw new Error('page 2 failed')
  },
}))

describe('render that fails part way', () => {
  it('keeps a page image from an earlier run and leaves no partial file', async () => {
    const { renderToPngs } = await import('../src/formats/render')
    const dir = tempDir()
    const pdf = writeMinimalPdf(join(dir, 'report.pdf'), ['one', 'two'])
    const earlier = join(dir, 'report-01.png')
    writeFileSync(earlier, 'earlier run')
    await expect(
      renderToPngs(pdf, { cwd: dir, env: {} }, { outDir: dir, scale: 1, log: () => {} }),
    ).rejects.toThrow('page 2 failed')
    expect(readFileSync(earlier, 'utf8')).toBe('earlier run')
    expect(readdirSync(dir).sort()).toEqual(['report-01.png', 'report.pdf'])
  })
})
