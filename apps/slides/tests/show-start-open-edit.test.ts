import { describe, expect, it, vi } from 'vitest'
import type { ActionCtx } from '../src/renderer/action-context'
import { flushActiveEdit } from '../src/renderer/active-edit'
import { startSlideShow } from '../src/renderer/show-actions'

vi.mock('../src/renderer/active-edit', () => ({
  flushActiveEdit: vi.fn(async () => {}),
  editCommitted: vi.fn(async () => {}),
  hasOpenEdit: () => true,
  caretOffset: () => 0,
  smartArtItemEdit: () => undefined,
}))

const ctxOf = (): ActionCtx => {
  const ctx = {
    slides: [{}, {}],
    current: 1,
    customShows: [],
    slideShow: null,
    presenter: null,
    editing: { sourceId: 'a' },
    showSetup: {},
    setSlideShow: vi.fn(),
    setEditing: vi.fn(),
    setCtxMenu: vi.fn(),
  } as unknown as ActionCtx
  ctx.latest = () => ctx
  return ctx
}

describe('a show started from an open text edit', () => {
  it('starts once the edit is committed', async () => {
    const ctx = ctxOf()
    startSlideShow(ctx, false)
    expect(ctx.setSlideShow).not.toHaveBeenCalled()
    await vi.waitFor(() => expect(ctx.setSlideShow).toHaveBeenCalledTimes(1))
  })

  it('still starts when the commit fails, and the next start is not held back', async () => {
    vi.mocked(flushActiveEdit).mockRejectedValueOnce(new Error('commit failed'))
    const ctx = ctxOf()
    startSlideShow(ctx, false)
    await vi.waitFor(() => expect(ctx.setSlideShow).toHaveBeenCalledTimes(1))
    const next = ctxOf()
    startSlideShow(next, false)
    await vi.waitFor(() => expect(next.setSlideShow).toHaveBeenCalledTimes(1))
  })
})
