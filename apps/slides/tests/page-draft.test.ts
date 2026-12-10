import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest'
import type { RenderSlide } from '@genoffice/pptx-render'
import {
  createPageDraftBoard,
  createPageDraftFeed,
  type PageDraft,
} from '../src/renderer/ai/page-draft'

const slideOf = (name: string) => ({ name }) as unknown as RenderSlide

describe('createPageDraftFeed', () => {
  beforeEach(() => vi.useFakeTimers())
  afterEach(() => vi.useRealTimers())

  it('builds the latest text, one build at a time, and shows only a page that grew', async () => {
    const shown: RenderSlide[] = []
    const calls: Array<{ partial: string; have: number }> = []
    let release: (v: { slide: RenderSlide; elements: number } | null) => void = () => undefined
    const feed = createPageDraftFeed({
      build: (partial, have) => {
        calls.push({ partial, have })
        return new Promise((done) => (release = done))
      },
      show: (slide) => shown.push(slide),
      intervalMs: 250,
    })
    feed.push('a')
    feed.push('ab')
    await vi.advanceTimersByTimeAsync(250)
    expect(calls).toEqual([{ partial: 'ab', have: 0 }])
    feed.push('abc')
    feed.push('abcd')
    await vi.advanceTimersByTimeAsync(1000)
    expect(calls).toHaveLength(1)
    release({ slide: slideOf('one'), elements: 1 })
    await vi.advanceTimersByTimeAsync(250)
    expect(shown).toEqual([slideOf('one')])
    expect(calls[1]).toEqual({ partial: 'abcd', have: 1 })
    release(null)
    await vi.advanceTimersByTimeAsync(250)
    expect(shown).toHaveLength(1)
    expect(calls).toHaveLength(2)
  })

  it('drops a build of an answer that started over, and shows nothing once closed', async () => {
    const shown: RenderSlide[] = []
    let release: (v: { slide: RenderSlide; elements: number } | null) => void = () => undefined
    const feed = createPageDraftFeed({
      build: () => new Promise((done) => (release = done)),
      show: (slide) => shown.push(slide),
      intervalMs: 250,
    })
    feed.push('first answer')
    await vi.advanceTimersByTimeAsync(250)
    feed.restart()
    feed.push('second')
    release({ slide: slideOf('stale'), elements: 3 })
    await vi.advanceTimersByTimeAsync(250)
    expect(shown).toEqual([])
    feed.close()
    release({ slide: slideOf('late'), elements: 1 })
    await vi.advanceTimersByTimeAsync(250)
    expect(shown).toEqual([])
  })
})

describe('createPageDraftBoard', () => {
  it('shows the earliest page, keeps a written page until it lands', () => {
    const published: Array<PageDraft | null> = []
    const board = createPageDraftBoard((d) => published.push(d))
    board.show(2, { slide: slideOf('p2') })
    board.show(1, { slide: slideOf('p1') })
    expect(published.at(-1)).toEqual({ slide: slideOf('p1') })
    board.written(1)
    board.show(2, { slide: slideOf('p2b') })
    expect(published.at(-1)).toEqual({ slide: slideOf('p1') })
    board.dropWritten()
    expect(published.at(-1)).toEqual({ slide: slideOf('p2b') })
    board.drop(2)
    expect(published.at(-1)).toBeNull()
    const n = published.length
    board.clear()
    board.dropWritten()
    expect(published).toHaveLength(n)
  })

  it('carries the slide a redone page replaces', () => {
    const published: Array<PageDraft | null> = []
    const board = createPageDraftBoard((d) => published.push(d))
    board.show(4, { slide: slideOf('redo'), at: 3 })
    expect(published.at(-1)).toEqual({ slide: slideOf('redo'), at: 3 })
  })
})
