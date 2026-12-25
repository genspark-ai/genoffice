import { resolve } from 'node:path'
import { beforeAll, describe, expect, it, vi } from 'vitest'

vi.mock('../../../node_modules/harfbuzzjs/dist/harfbuzz.wasm?asset', () => ({
  default: resolve(process.cwd(), '../../node_modules/harfbuzzjs/dist/harfbuzz.wasm'),
}))

import { shapedFamily, shapedMetricsReady } from '../src/main/shaped-metrics'

const serif = { family: 'Georgia', serif: true, bytes: () => null }

describe.runIf(process.platform === 'darwin')(
  'the face that draws Arabic the requested one lacks',
  () => {
    beforeAll(() => shapedMetricsReady())

    it('is Arial, or Times New Roman for a face with serifs', () => {
      const word = '\u0627\u0644\u0628\u0646\u064a\u0629'
      expect(shapedFamily(word)).toBe('Arial')
      expect(shapedFamily(word, serif)).toBe('Times New Roman')
    })

    it('is one that has every letter of the text, not only its first', () => {
      for (const word of ['\u0628\u063b\u0627', '\u0628\u076e\u0627']) {
        expect(shapedFamily(word)).toBe('Geeza Pro')
        expect(shapedFamily(word, serif)).toBe('Geeza Pro')
      }
    })
  },
)
