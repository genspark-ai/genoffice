import { afterEach, describe, expect, it, vi } from 'vitest'
import { createSlidesSkill, type DeckAccess } from '../src/renderer/ai/slides-skill'
import type { RenderSlide } from '@genoffice/pptx-render'

const access: DeckAccess = {
  getSlides: () => [] as RenderSlide[],
  getCurrent: () => 0,
  getSelectedIds: () => [],
  applySlide: () => {},
  applyDeck: () => {},
  fitWidthPx: 1280,
}

describe('analyze_media', () => {
  afterEach(() => vi.unstubAllGlobals())

  it('pages a long analysis instead of cutting it, analyzing the media once', async () => {
    const whole = 'a'.repeat(24_000) + 'b'.repeat(6_000)
    const analyzeMedia = vi.fn(async () => ({ text: whole }))
    vi.stubGlobal('window', { slidesApi: { analyzeMedia } })
    const skill = createSlidesSkill(access)
    const input = { mediaUrls: ['https://x/talk.mp4'], requirements: 'key points' }

    const first = await skill.executeTool({ id: '1', name: 'analyze_media', input })
    expect(first.output).toContain(
      'total characters 30000, this slice 0-24000 (not finished, continue with offset=24000)',
    )
    expect(first.output.endsWith('a'.repeat(100))).toBe(true)

    const rest = await skill.executeTool({
      id: '2',
      name: 'analyze_media',
      input: { ...input, offset: 24_000 },
    })
    expect(rest.output).toBe(
      `Analysis, total characters 30000, this slice 24000-30000\n${'b'.repeat(6_000)}`,
    )
    expect(analyzeMedia).toHaveBeenCalledTimes(1)
  })

  it('returns a short analysis as it is', async () => {
    vi.stubGlobal('window', {
      slidesApi: { analyzeMedia: async () => ({ text: 'Three points.' }) },
    })
    const r = await createSlidesSkill(access).executeTool({
      id: '1',
      name: 'analyze_media',
      input: { mediaUrls: ['https://x/a.png'], requirements: 'describe' },
    })
    expect(r.output).toBe('Three points.')
  })
})
