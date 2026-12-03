import { afterEach, describe, expect, it, vi } from 'vitest'
import type { ActionCtx } from '../src/renderer/action-context'

vi.mock('../src/renderer/table-actions', () => ({ targetCellRefs: () => undefined }))

import { onElementTextOutline } from '../src/renderer/style-actions'

const setElementFont = vi.fn(async () => ({ nodes: [] }))
const ctxOf = (over: Record<string, unknown> = {}) =>
  ({
    current: 2,
    selectedIds: ['a', 'b'],
    groupIdOf: () => null,
    findNodeCtx: (id: string) => ({ node: { type: 'shape', sourceId: id } }),
    applySlide: vi.fn(),
    ...over,
  }) as unknown as ActionCtx

describe('Text Outline on the selected objects', () => {
  afterEach(() => {
    setElementFont.mockClear()
    vi.unstubAllGlobals()
  })
  const stub = () => vi.stubGlobal('window', { slidesApi: { setElementFont } })

  it('sends the weight in EMU for every selected object and applies the result', async () => {
    stub()
    const ctx = ctxOf()
    await onElementTextOutline(ctx, { color: '#0000FF', widthPt: 2.25 })
    expect(setElementFont).toHaveBeenCalledWith({
      slideIndex: 2,
      sourceIds: ['a', 'b'],
      outline: { color: '#0000FF', widthEmu: 28575 },
    })
    expect(ctx.applySlide).toHaveBeenCalledWith(2, { nodes: [] })
  })

  it('No Outline sends null, and a member of an entered group names its group', async () => {
    stub()
    await onElementTextOutline(ctxOf({ selectedIds: ['m'], groupIdOf: () => 'g1' }), null)
    expect(setElementFont).toHaveBeenCalledWith({
      slideIndex: 2,
      sourceIds: ['m'],
      outline: null,
      groupId: 'g1',
    })
  })

  it('a weight pick sends the weight alone and a colour pick the colour alone', async () => {
    stub()
    await onElementTextOutline(ctxOf(), { widthPt: 3 })
    expect(setElementFont).toHaveBeenLastCalledWith(
      expect.objectContaining({ outline: { widthEmu: 38100 } }),
    )
    await onElementTextOutline(ctxOf(), { color: '#FF0000' })
    expect(setElementFont).toHaveBeenLastCalledWith(
      expect.objectContaining({ outline: { color: '#FF0000' } }),
    )
  })

  it('does nothing with no selection', async () => {
    stub()
    await onElementTextOutline(ctxOf({ selectedIds: [] }), null)
    expect(setElementFont).not.toHaveBeenCalled()
  })
})
