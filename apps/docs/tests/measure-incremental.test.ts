import { describe, expect, it } from 'vitest'
import { measureBlocks } from '../src/renderer/pagination'

const rectOf = (top: number, height: number) =>
  ({
    top,
    height,
    bottom: top + height,
    left: 0,
    right: 100,
    width: 100,
    x: 0,
    y: top,
    toJSON: () => ({}),
  }) as DOMRect

/** four paragraphs in a mocked flow: their rects come from `rects` */
function flow() {
  const pm = document.createElement('div')
  const rects = [
    { top: 0, height: 20 },
    { top: 20, height: 20 },
    { top: 40, height: 20 },
    { top: 60, height: 20 },
  ]
  const ps = rects.map((_, i) => {
    const el = document.createElement('p')
    el.textContent = `p${i}`
    el.getBoundingClientRect = () => rectOf(rects[i].top, rects[i].height)
    pm.appendChild(el)
    return el
  })
  return { pm, ps, rects }
}

const shape = (r: ReturnType<typeof measureBlocks>) =>
  r.blocks.map((b) => [b.el, Math.round(b.top * 100) / 100, Math.round(b.height * 100) / 100])

describe('measureBlocks — incremental prefix reuse (dirtyFrom)', () => {
  it('reuses the prefix before the first changed child and matches a full pass', () => {
    const { pm, ps, rects } = flow()
    const first = measureBlocks(pm, 0, 1)
    expect(first.trace).toBeDefined()
    // edit the third paragraph: taller, pushing the fourth down
    rects[2].height = 50
    rects[3].top = 90
    const full = measureBlocks(pm, 0, 1)
    const inc = measureBlocks(pm, 0, 1, undefined, false, undefined, {
      dirtyEl: ps[2],
      trace: first.trace,
    })
    expect(inc.reusedChildren).toBe(2)
    expect(shape(inc)).toEqual(shape(full))
    expect(inc.trace?.steps.length).toBe(4)
  })

  it('falls back to a full measure when a prefix child changed geometry in place', () => {
    const { pm, ps, rects } = flow()
    const first = measureBlocks(pm, 0, 1)
    rects[0].height = 30
    rects[1].top = 30
    rects[2].top = 50
    rects[3].top = 70
    const full = measureBlocks(pm, 0, 1)
    const inc = measureBlocks(pm, 0, 1, undefined, false, undefined, {
      dirtyEl: ps[2],
      trace: first.trace,
    })
    expect(inc.reusedChildren).toBe(0)
    expect(shape(inc)).toEqual(shape(full))
  })

  it('keeps reusing the prefix when only the viewport origin shifts (scroll)', () => {
    const { pm, ps, rects } = flow()
    const first = measureBlocks(pm, 0, 1)
    // the whole canvas scrolled: every rect top shifted by the same delta
    for (const r of rects) r.top -= 120
    const full = measureBlocks(pm, -120, 1)
    const inc = measureBlocks(pm, -120, 1, undefined, false, undefined, {
      dirtyEl: ps[2],
      trace: first.trace,
    })
    expect(inc.reusedChildren).toBe(2)
    expect(shape(inc)).toEqual(shape(full))
  })

  it('falls back without a dirty element and handles a replaced suffix child', () => {
    const { pm, ps, rects } = flow()
    const first = measureBlocks(pm, 0, 1)
    const noDirty = measureBlocks(pm, 0, 1, undefined, false, undefined, {
      dirtyEl: null,
      trace: first.trace,
    })
    expect(noDirty.reusedChildren).toBe(0)
    // replace the last paragraph with a new element at the same place
    const next = document.createElement('p')
    next.textContent = 'new'
    rects[3].height = 35
    next.getBoundingClientRect = () => rectOf(rects[3].top, rects[3].height)
    pm.replaceChild(next, ps[3])
    const full = measureBlocks(pm, 0, 1)
    const inc = measureBlocks(pm, 0, 1, undefined, false, undefined, {
      dirtyEl: ps[2],
      trace: first.trace,
    })
    expect(inc.reusedChildren).toBe(2)
    expect(shape(inc)).toEqual(shape(full))
  })
})
