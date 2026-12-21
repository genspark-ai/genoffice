import { describe, expect, it, vi } from 'vitest'
import type { RenderNode, RenderSlide } from '@genoffice/pptx-render'
import { handleSlidesControl, type SlidesControlState } from '../src/renderer/control'

const node = (id: string, extra: Partial<RenderNode> = {}): RenderNode =>
  ({
    id: `n_${id}`,
    sourceId: `s_${id}`,
    durableId: `e_${id}`,
    type: 'shape',
    ...extra,
  }) as RenderNode

const slide = (nodes: RenderNode[]): RenderSlide => ({ nodes }) as RenderSlide

function state(overrides: Partial<SlidesControlState> = {}): SlidesControlState {
  return {
    slides: [
      slide([node('1'), node('deco', { decoration: true })]),
      slide([node('2'), { ...node('g'), type: 'group', children: [node('inner')] } as RenderNode]),
    ],
    path: '/deck.pptx',
    showRunning: false,
    masterOpen: false,
    show: null,
    showSettled: () => Promise.resolve(),
    zoom: vi.fn(() => ({ percent: 100, changed: true })),
    current: 0,
    selectedIds: [],
    setCurrent: vi.fn(),
    setSelectedIds: vi.fn(),
    clearEditing: vi.fn(),
    ...overrides,
  }
}

describe('slides control hook', () => {
  it('answers not_ready until a deck is loaded', () => {
    expect(handleSlidesControl({ cmd: 'selection' }, state({ slides: [] }))).toEqual({
      status: 'not_ready',
    })
  })

  it('moves to the slide and selects the element by durable id', () => {
    const s = state()
    const reply = handleSlidesControl(
      { cmd: 'goto', target: { kind: 'slide', slide: 1, el: 'e_2' } },
      s,
    )
    expect(reply).toEqual({ status: 'ok', result: { slide: 1, element: 'e_2', type: 'shape' } })
    expect(s.setCurrent).toHaveBeenCalledWith(1)
    expect(s.setSelectedIds).toHaveBeenCalledWith(['s_2'])
    expect(s.clearEditing).toHaveBeenCalled()
  })

  it('selects the enclosing top-level group for an element nested in a group', () => {
    const s = state()
    const reply = handleSlidesControl(
      { cmd: 'goto', target: { kind: 'slide', slide: 1, el: 'e_inner' } },
      s,
    )
    expect(reply).toMatchObject({ status: 'ok', result: { element: 'e_g', type: 'group' } })
    expect(s.setSelectedIds).toHaveBeenCalledWith(['s_g'])
  })

  it('reports the valid range and the selectable ids on a miss', () => {
    const s = state()
    expect(
      handleSlidesControl({ cmd: 'goto', target: { kind: 'slide', slide: 5 } }, s),
    ).toMatchObject({
      status: 'error',
      error: { reason: 'out_of_range', detail: { valid_range: '0-1' } },
    })
    expect(
      handleSlidesControl({ cmd: 'goto', target: { kind: 'slide', slide: 0, el: 'e_9' } }, s),
    ).toMatchObject({
      status: 'error',
      error: { reason: 'target_not_found', detail: { available: ['e_1'] } },
    })
    expect(s.setCurrent).not.toHaveBeenCalled()
  })

  it('reads a selection inside an entered group', () => {
    const s = state({ current: 1, selectedIds: ['s_inner'] })
    expect(handleSlidesControl({ cmd: 'selection' }, s)).toEqual({
      status: 'ok',
      result: { slide: 1, elements: ['e_inner'], types: ['shape'] },
    })
  })

  it('reads the selection back as durable ids', () => {
    const s = state({ current: 1, selectedIds: ['s_2'] })
    expect(handleSlidesControl({ cmd: 'selection' }, s)).toEqual({
      status: 'ok',
      result: { slide: 1, elements: ['e_2'], types: ['shape'] },
    })
  })

  it('steps through slides for a view request, also in a deck that was never saved', () => {
    const s = state({ path: null })
    expect(handleSlidesControl({ cmd: 'view', view: { step: 'next', times: 5 } }, s)).toEqual({
      status: 'ok',
      result: { moved: true, at: 'slide 2 of 2' },
    })
    expect(s.setCurrent).toHaveBeenCalledWith(1)
    const last = state({ current: 1 })
    expect(handleSlidesControl({ cmd: 'view', view: { step: 'down' } }, last)).toEqual({
      status: 'ok',
      result: { moved: false, at: 'slide 2 of 2' },
    })
    expect(last.setCurrent).not.toHaveBeenCalled()
    expect(handleSlidesControl({ cmd: 'view', view: { page: 1 } }, last)).toMatchObject({
      result: { moved: true, at: 'slide 1 of 2' },
    })
    expect(handleSlidesControl({ cmd: 'view', view: { page: 3 } }, last)).toMatchObject({
      status: 'error',
      error: { reason: 'out_of_range' },
    })
  })

  it('steps a running show instead of the editor, and says when the show did not move', async () => {
    let pos = 0
    const nav = vi.fn((action: { type: string; slideNumber?: number }) => {
      if (action.type === 'next') pos = Math.min(1, pos + 1)
      if (action.type === 'prev') pos = Math.max(0, pos - 1)
      if (action.type === 'goto') pos = action.slideNumber! - 1
      return 'ran' as const
    })
    const s = state({
      showRunning: true,
      show: { nav, at: () => ({ pos, slide: pos + 1, ended: false }) },
    })
    expect(await handleSlidesControl({ cmd: 'view', view: { step: 'previous' } }, s)).toEqual({
      status: 'ok',
      result: { moved: false, at: 'slide 1 of 2 in the slide show' },
    })
    expect(await handleSlidesControl({ cmd: 'view', view: { step: 'next', times: 2 } }, s)).toEqual(
      { status: 'ok', result: { moved: true, at: 'slide 2 of 2 in the slide show' } },
    )
    expect(nav).toHaveBeenCalledTimes(3)
    expect(await handleSlidesControl({ cmd: 'view', view: { page: 1 } }, s)).toMatchObject({
      result: { moved: true, at: 'slide 1 of 2 in the slide show' },
    })
    expect(nav).toHaveBeenLastCalledWith({ type: 'goto', slideNumber: 1 })
    expect(s.setCurrent).not.toHaveBeenCalled()
    expect(await handleSlidesControl({ cmd: 'view', view: { zoom: 'in' } }, s)).toMatchObject({
      status: 'error',
      error: { reason: 'unsupported' },
    })
  })

  it('waits for a show that has not mounted and reports one that takes no steps', async () => {
    expect(
      await handleSlidesControl(
        { cmd: 'view', view: { step: 'next' } },
        state({ showRunning: true }),
      ),
    ).toEqual({ status: 'not_ready' })
    const held = state({
      showRunning: true,
      show: { nav: () => 'held', at: () => ({ pos: 0, slide: 1, ended: false }) },
    })
    expect(await handleSlidesControl({ cmd: 'view', view: { step: 'next' } }, held)).toMatchObject({
      status: 'error',
      error: { reason: 'unsupported' },
    })
    // blacked out, the first step only brings the slide back, as a key does: the rest are not sent
    const nav = vi.fn(() => 'restored' as const)
    const blank = state({
      showRunning: true,
      show: { nav, at: () => ({ pos: 0, slide: 1, ended: false }) },
    })
    expect(
      await handleSlidesControl({ cmd: 'view', view: { step: 'previous', times: 3 } }, blank),
    ).toEqual({
      status: 'ok',
      result: { moved: true, at: 'slide 1 of 2 in the slide show, back from the blank screen' },
    })
    expect(nav).toHaveBeenCalledTimes(1)
  })

  it('leaves the master view alone and zooms the editor', () => {
    expect(
      handleSlidesControl({ cmd: 'view', view: { step: 'next' } }, state({ masterOpen: true })),
    ).toMatchObject({ status: 'error', error: { reason: 'unsupported' } })
    const s = state({ zoom: vi.fn(() => ({ percent: 150, changed: true })) })
    expect(handleSlidesControl({ cmd: 'view', view: { zoom: 150 } }, s)).toEqual({
      status: 'ok',
      result: { moved: true, at: 'zoom 150%' },
    })
  })
})
