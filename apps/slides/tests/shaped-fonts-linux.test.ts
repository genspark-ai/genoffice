import { resolve } from 'node:path'
import { describe, expect, it, vi } from 'vitest'

vi.mock('../../../node_modules/harfbuzzjs/dist/harfbuzz.wasm?asset', () => ({
  default: resolve(process.cwd(), '../../node_modules/harfbuzzjs/dist/harfbuzz.wasm'),
}))

import { shapedFontTable } from '../src/main/shaped-metrics'

describe('complex-script fallback fonts on Linux (#3520 item 9)', () => {
  it('configures candidates for every complex script', () => {
    const rows = shapedFontTable('linux')
    for (const script of ['arabic', 'hebrew', 'thai', 'devanagari']) {
      const hits = rows.filter((r) => r.script === script)
      expect(hits.length, script).toBeGreaterThan(0)
      expect(hits.every((r) => r.file.startsWith('/usr/share/fonts/'))).toBe(true)
    }
    // Arabic has both a sans and a serif stand-in (PowerPoint's Arial / Times split)
    expect(rows.some((r) => r.script === 'arabic' && r.serif)).toBe(true)
    expect(rows.some((r) => r.script === 'arabic' && !r.serif)).toBe(true)
  })

  it('still exposes the macOS and Windows tables', () => {
    expect(shapedFontTable('darwin').length).toBeGreaterThan(0)
    expect(shapedFontTable('win32').length).toBeGreaterThan(0)
  })
})
