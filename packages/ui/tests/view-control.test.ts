import { describe, expect, it } from 'vitest'
import { scrollScreens, scrolledTo, viewFlow, zoomStop } from '../src/view-control'

const scroller = (scrollTop = 0) => ({
  scrollTop,
  scrollLeft: 0,
  scrollHeight: 3000,
  clientHeight: 1000,
  clientWidth: 800,
})

describe('view control', () => {
  it('scrolls a screen less a line of overlap, and to either edge', () => {
    const el = scroller()
    expect(scrollScreens(el, 'down', 2)).toBe(true)
    expect(el.scrollTop).toBe(1920)
    expect(scrollScreens(el, 'previous')).toBe(true)
    expect(el.scrollTop).toBe(960)
    expect(scrollScreens(el, 'start')).toBe(true)
    expect(scrollScreens(el, 'start')).toBe(false)
    expect(scrollScreens(el, 'right')).toBe(true)
    expect(el.scrollLeft).toBe(760)
  })

  it('names where a document without pages is', () => {
    expect(scrolledTo(0, 2000)).toBe('the top')
    expect(scrolledTo(500, 2000)).toBe('25% of the way down')
    expect(scrolledTo(2000, 2000)).toBe('the end')
    expect(scrolledTo(0, 0)).toBe('the top')
  })

  it('answers a view request for a continuous document', () => {
    let percent = 100
    const host = {
      scroller: () => scroller(),
      zoom: { now: 190, min: 50, max: 200, step: 10, set: (next: number) => (percent = next) },
    }
    expect(viewFlow({ step: 'end' }, host)).toEqual({
      status: 'ok',
      result: { moved: true, at: 'the end' },
    })
    expect(viewFlow({ zoom: 'in' }, host)).toEqual({
      status: 'ok',
      result: { moved: true, at: 'zoom 200%' },
    })
    expect(percent).toBe(200)
    expect(viewFlow({ zoom: 'fit' }, host)).toMatchObject({ result: { at: 'zoom 100%' } })
    expect(viewFlow({ page: 3 }, host)).toMatchObject({ error: { reason: 'unsupported' } })
  })

  it("steps through an app's zoom stops and keeps a percent inside them", () => {
    const stops = [0.5, 1, 1.5, 2]
    expect(zoomStop(stops, 1, 'in')).toBe(1.5)
    expect(zoomStop(stops, 1.2, 'out')).toBe(1)
    expect(zoomStop(stops, 2, 'in')).toBe(2)
    expect(zoomStop(stops, 1, 9)).toBe(2)
  })
})
