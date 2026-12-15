import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { createCloseStateQuery, type CloseQueryTarget } from '../src/main/close-state-query'

function target(state: { destroyed?: boolean; crashed?: boolean } = {}) {
  const gone = new Set<() => void>()
  const sent: string[] = []
  const contents: CloseQueryTarget = {
    id: 7,
    isDestroyed: () => state.destroyed === true,
    isCrashed: () => state.crashed === true,
    send: (channel) => void sent.push(channel),
    once: (_event, listener) => gone.add(listener),
    removeListener: (_event, listener) => gone.delete(listener),
  }
  return { contents, sent, gone, crash: () => [...gone].forEach((listener) => listener()) }
}

describe('docs close-state query', () => {
  beforeEach(() => void vi.useFakeTimers())
  afterEach(() => void vi.useRealTimers())

  it('resolves with the renderer reply and drops its crash listener', async () => {
    const { contents, sent, gone } = target()
    const closeState = createCloseStateQuery()
    const pending = closeState.query(contents)
    closeState.answer(7, { dirty: true, autoSave: true, filePath: '/a.docx' })
    await expect(pending).resolves.toEqual({ dirty: true, autoSave: true, filePath: '/a.docx' })
    expect(sent).toEqual(['docs:close-check'])
    expect(gone.size).toBe(0)
  })

  it('fails closed when the renderer never replies', async () => {
    const { contents } = target()
    const pending = createCloseStateQuery().query(contents)
    vi.advanceTimersByTime(2000)
    await expect(pending).resolves.toEqual({ dirty: true, autoSave: false, unresponsive: true })
  })

  it('does not ask a crashed or destroyed renderer', async () => {
    for (const state of [{ crashed: true }, { destroyed: true }]) {
      const { contents, sent } = target(state)
      await expect(createCloseStateQuery().query(contents)).resolves.toEqual({
        dirty: false,
        autoSave: false,
      })
      expect(sent).toEqual([])
    }
  })

  it('settles clean at once when the renderer dies mid-query', async () => {
    const { contents, crash } = target()
    const closeState = createCloseStateQuery()
    const pending = closeState.query(contents)
    crash()
    await expect(pending).resolves.toEqual({ dirty: false, autoSave: false })
    expect(vi.getTimerCount()).toBe(0)
  })

  it('shares one query between concurrent callers and starts fresh afterwards', async () => {
    const { contents, sent } = target()
    const closeState = createCloseStateQuery()
    const first = closeState.query(contents)
    expect(closeState.query(contents)).toBe(first)
    closeState.answer(7, { dirty: false, autoSave: false })
    await first
    void closeState.query(contents)
    expect(sent).toHaveLength(2)
  })
})
