import { describe, expect, it, vi } from 'vitest'
import { handlePdfControl, type PdfControlState } from '../src/renderer/control'

const state = (overrides: Partial<PdfControlState> = {}): PdfControlState => ({
  loaded: true,
  pageCount: 4,
  currentPage: 2,
  scrollToPage: vi.fn(),
  selectedText: () => '',
  scroller: () => null,
  pageNow: () => overrides.currentPage ?? 2,
  pageAtTop: () => overrides.currentPage ?? 2,
  stepPage: (page, dir) => Math.min(4, Math.max(1, page + dir)),
  zoom: () => ({ percent: 100, changed: true }),
  ...overrides,
})

describe('pdf control hook', () => {
  it('scrolls to a page inside the document and rejects one outside it', () => {
    const s = state()
    expect(handlePdfControl({ cmd: 'goto', target: { kind: 'page', page: 3 } }, s)).toEqual({
      status: 'ok',
      result: { page: 3 },
    })
    expect(s.scrollToPage).toHaveBeenCalledWith(3)
    expect(handlePdfControl({ cmd: 'goto', target: { kind: 'page', page: 0 } }, s)).toMatchObject({
      status: 'error',
      error: { reason: 'out_of_range', detail: { valid_range: '1-4' } },
    })
  })

  it('reports the current page and any selected text, or not_ready before the file loads', () => {
    expect(handlePdfControl({ cmd: 'selection' }, state({ loaded: false }))).toEqual({
      status: 'not_ready',
    })
    expect(handlePdfControl({ cmd: 'selection' }, state({ selectedText: () => 'quoted' }))).toEqual(
      {
        status: 'ok',
        result: { page: 2, text: 'quoted' },
      },
    )
  })

  it('turns pages from the one at the top of the window and says when it is at the last', () => {
    const el = {
      scrollTop: 1000,
      scrollLeft: 0,
      scrollHeight: 4000,
      clientHeight: 800,
      clientWidth: 600,
    }
    const s = state({
      scroller: () => el as unknown as HTMLElement,
      pageAtTop: () => el.scrollTop / 1000 + 1,
      // the last page is shorter than the window: the scroll stops before its top
      scrollToPage: vi.fn((page: number) => {
        el.scrollTop = Math.min(3000, (page - 1) * 1000)
      }),
    })
    expect(handlePdfControl({ cmd: 'view', view: { step: 'next', times: 2 } }, s)).toEqual({
      status: 'ok',
      result: { moved: true, at: 'page 4 of 4' },
    })
    expect(s.scrollToPage).toHaveBeenCalledWith(4)
    expect(handlePdfControl({ cmd: 'view', view: { step: 'next' } }, s)).toEqual({
      status: 'ok',
      result: { moved: false, at: 'page 4 of 4' },
    })
    expect(handlePdfControl({ cmd: 'view', view: { page: 1 } }, s)).toMatchObject({
      result: { moved: true, at: 'page 1 of 4' },
    })
    expect(handlePdfControl({ cmd: 'view', view: { page: 9 } }, s)).toMatchObject({
      status: 'error',
      error: { reason: 'out_of_range' },
    })
  })

  it('scrolls a screenful and reports the page that leaves in view', () => {
    const el = {
      scrollTop: 0,
      scrollLeft: 0,
      scrollHeight: 4000,
      clientHeight: 800,
      clientWidth: 600,
    }
    const s = state({
      scroller: () => el as unknown as HTMLElement,
      pageNow: () => (el.scrollTop < 1000 ? 1 : 2),
    })
    expect(handlePdfControl({ cmd: 'view', view: { step: 'down', times: 2 } }, s)).toEqual({
      status: 'ok',
      result: { moved: true, at: 'page 2 of 4' },
    })
    expect(el.scrollTop).toBe(1520)
    expect(handlePdfControl({ cmd: 'view', view: { step: 'up', times: 9 } }, s)).toMatchObject({
      result: { moved: true },
    })
  })

  it('zooms through the hook and answers with the percent', () => {
    const zoom = vi.fn(() => ({ percent: 125, changed: true }))
    expect(handlePdfControl({ cmd: 'view', view: { zoom: 'in' } }, state({ zoom }))).toEqual({
      status: 'ok',
      result: { moved: true, at: 'zoom 125%' },
    })
    expect(zoom).toHaveBeenCalledWith('in')
    const top = state({ zoom: () => ({ percent: 800, changed: false }) })
    expect(handlePdfControl({ cmd: 'view', view: { zoom: 'in' } }, top)).toEqual({
      status: 'ok',
      result: { moved: false, at: 'zoom 800%' },
    })
  })
})
