import { readFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { afterEach, describe, expect, it, vi } from 'vitest'

import {
  CAPTIONLESS_CLASS,
  COMPACT_CLASS,
  SNUG_CLASS,
  TIGHT_CLASS,
  fitRibbon,
  installRibbonFit,
} from '../src/renderer/ribbon-fit'

const NONE = { tight: false, snug: false, captionless: false }

/// A band whose width depends on the classes fitRibbon sets, the way the real
/// layout does: `tight` is what the tight metrics give back, `gaps` what the
/// cells between groups give back once they squeeze, and `captions` what the
/// big buttons' captions add across the band.
function band(clientWidth: number, content: number, tight = 0, gaps = 0, captions = 0) {
  const set = new Set<string>()
  const saves: Record<string, number> = {
    [TIGHT_CLASS]: tight,
    [SNUG_CLASS]: gaps,
    [CAPTIONLESS_CLASS]: captions,
  }
  return {
    set,
    clientWidth,
    classList: {
      add: (c: string) => void set.add(c),
      remove: (c: string) => void set.delete(c),
    },
    get scrollWidth() {
      return [...set].reduce((width, c) => width - (saves[c] ?? 0), content)
    },
  }
}

describe('fitRibbon', () => {
  it('leaves the band untouched when it fits', () => {
    const b = band(1000, 900, 100, 20, 80)
    expect(fitRibbon(b)).toEqual(NONE)
    expect([...b.set]).toEqual([])
  })

  it('goes tight first and stops there when that is enough', () => {
    const b = band(850, 900, 100, 20, 80)
    expect(fitRibbon(b)).toEqual({ ...NONE, tight: true })
    expect([...b.set]).toEqual([TIGHT_CLASS])
  })

  it('squeezes the cells between groups before any caption goes', () => {
    // tight 800 in 790: the cells give back 20, and the captions stay
    const b = band(790, 900, 100, 20, 80)
    expect(fitRibbon(b)).toEqual({ tight: true, snug: true, captionless: false })
    expect(b.set.has(CAPTIONLESS_CLASS)).toBe(false)
    expect(b.scrollWidth).toBe(780)
  })

  it('hides the big captions once spacing has nothing left to give', () => {
    const b = band(750, 900, 100, 20, 80)
    expect(fitRibbon(b)).toEqual({ tight: true, snug: true, captionless: true })
    expect(b.scrollWidth).toBe(700)
  })

  it('leaves a band that fits no way at all to scroll, with every step taken', () => {
    const b = band(600, 900, 100, 20, 80)
    expect(fitRibbon(b)).toEqual({ tight: true, snug: true, captionless: true })
    expect(b.scrollWidth).toBe(700)
  })

  it('gives every step back, in reverse, as the window grows', () => {
    const b = band(750, 900, 100, 20, 80)
    fitRibbon(b)
    b.clientWidth = 790
    expect(fitRibbon(b)).toEqual({ tight: true, snug: true, captionless: false })
    b.clientWidth = 850
    expect(fitRibbon(b)).toEqual({ ...NONE, tight: true })
    b.clientWidth = 1000
    expect(fitRibbon(b)).toEqual(NONE)
    expect([...b.set]).toEqual([])
  })

  it('settles on one state at a threshold, whichever state it comes from', () => {
    // 780 is exactly what the snug band needs: fitted from the captionless
    // band and from the untouched one, it lands on snug both times, and again
    // on every later pass
    const from = band(700, 900, 100, 20, 80)
    fitRibbon(from)
    from.clientWidth = 780
    const fresh = band(780, 900, 100, 20, 80)
    for (const b of [from, fresh]) {
      const first = fitRibbon(b)
      expect(first).toEqual({ tight: true, snug: true, captionless: false })
      expect(fitRibbon(b)).toEqual(first)
    }
  })

  it('tolerates the 1px a fractional zoom rounds up', () => {
    expect(fitRibbon(band(899, 900, 100, 20, 80))).toEqual(NONE)
  })

  it('takes no step in compact density, however far the band overflows', () => {
    const b = band(600, 900, 100, 20, 80)
    expect(fitRibbon(b, true)).toEqual(NONE)
    expect([...b.set]).toEqual([])
  })

  it('gives back the steps it had taken when the density turns compact', () => {
    const b = band(750, 900, 100, 20, 80)
    fitRibbon(b)
    expect(fitRibbon(b, true)).toEqual(NONE)
    expect([...b.set]).toEqual([])
    expect(fitRibbon(b)).toEqual({ tight: true, snug: true, captionless: true })
  })
})

describe('installRibbonFit', () => {
  afterEach(() => vi.unstubAllGlobals())

  /// jsdom lays nothing out: the band reports the widths the test gives it,
  /// its content narrowing by 100 per step taken
  function ribbon(clientWidth: number, content: number) {
    const root = document.createElement('div')
    const body = document.createElement('div')
    body.setAttribute('data-ribbon-body', '')
    root.append(body)
    const size = { clientWidth }
    Object.defineProperty(body, 'clientWidth', { get: () => size.clientWidth })
    Object.defineProperty(body, 'scrollWidth', {
      get: () => content - 100 * body.classList.length,
    })
    return { root, body, size }
  }

  /// the observers the browser has and jsdom lacks, and frames run by hand
  function layoutObservers() {
    const frames: FrameRequestCallback[] = []
    const resized: Array<() => void> = []
    let disconnected = 0
    vi.stubGlobal('requestAnimationFrame', (cb: FrameRequestCallback) => frames.push(cb))
    vi.stubGlobal('cancelAnimationFrame', () => void frames.splice(0))
    vi.stubGlobal(
      'ResizeObserver',
      class {
        constructor(private readonly cb: () => void) {}
        observe() {
          resized.push(this.cb)
        }
        disconnect() {
          disconnected++
        }
      },
    )
    return {
      frame: () => frames.splice(0).forEach((cb) => cb(0)),
      resize: () => resized.forEach((cb) => cb()),
      pending: () => frames.length,
      disconnected: () => disconnected,
    }
  }

  it('does nothing in a DOM without layout observers', () => {
    vi.stubGlobal('ResizeObserver', undefined)
    const { root, body } = ribbon(700, 900)
    const dispose = installRibbonFit(root)
    expect(body.className).toBe('')
    expect(() => dispose()).not.toThrow()
  })

  it('fits the band once installed and again when the ribbon resizes', () => {
    const view = layoutObservers()
    const { root, body, size } = ribbon(750, 900)
    const dispose = installRibbonFit(root)
    view.frame()
    expect([...body.classList]).toEqual([TIGHT_CLASS, SNUG_CLASS])
    size.clientWidth = 1000
    view.resize()
    view.frame()
    expect([...body.classList]).toEqual([])
    dispose()
  })

  it('fits again when the content of the band changes', async () => {
    const view = layoutObservers()
    const { root, body } = ribbon(850, 900)
    const dispose = installRibbonFit(root)
    view.frame()
    expect([...body.classList]).toEqual([TIGHT_CLASS])
    expect(view.pending()).toBe(0)
    body.append(document.createElement('button'))
    await Promise.resolve()
    expect(view.pending()).toBe(1)
    dispose()
  })

  it('does not take its own class changes for a change of content', async () => {
    const view = layoutObservers()
    const { root } = ribbon(650, 900)
    const dispose = installRibbonFit(root)
    view.frame()
    await Promise.resolve()
    expect(view.pending()).toBe(0)
    dispose()
  })

  it('leaves a collapsed band as it was and fits it when it comes back', async () => {
    const view = layoutObservers()
    const { root, body, size } = ribbon(750, 900)
    const dispose = installRibbonFit(root)
    view.frame()
    // display: none reports no width at all
    size.clientWidth = 0
    root.classList.add('ribbon-collapsed')
    await Promise.resolve()
    view.frame()
    expect([...body.classList]).toEqual([TIGHT_CLASS, SNUG_CLASS])
    size.clientWidth = 850
    root.classList.remove('ribbon-collapsed')
    await Promise.resolve()
    view.frame()
    expect([...body.classList]).toEqual([TIGHT_CLASS])
    dispose()
  })

  it('follows the density: no step while compact, the ladder again after', async () => {
    const view = layoutObservers()
    const { root, body } = ribbon(650, 900)
    const dispose = installRibbonFit(root)
    view.frame()
    expect([...body.classList]).toEqual([TIGHT_CLASS, SNUG_CLASS, CAPTIONLESS_CLASS])
    root.classList.add(COMPACT_CLASS)
    await Promise.resolve()
    view.frame()
    expect([...body.classList]).toEqual([])
    root.classList.remove(COMPACT_CLASS)
    await Promise.resolve()
    view.frame()
    expect([...body.classList]).toEqual([TIGHT_CLASS, SNUG_CLASS, CAPTIONLESS_CLASS])
    dispose()
  })

  it('stops watching once disposed', () => {
    const view = layoutObservers()
    const { root, body } = ribbon(750, 900)
    installRibbonFit(root)()
    expect(view.disconnected()).toBe(1)
    view.frame()
    expect(body.className).toBe('')
  })
})

/// jsdom applies no stylesheet, so what the steps look like is pinned on the
/// rules themselves.
describe('ribbon fit stylesheet', () => {
  const here = dirname(fileURLToPath(import.meta.url))
  const css = readFileSync(join(here, '../src/renderer/styles.css'), 'utf8')
  const BAND = '.ribbon:not(.ribbon-compact) .ribbon-body'

  it('hides the captions from the eye only', () => {
    const rule = `${BAND}.ribbon-captionless .rb-big > span:not(.rb-big-icon) {`
    const at = css.indexOf(rule)
    expect(at).toBeGreaterThan(-1)
    expect(css.slice(at)).toMatch(/^[^}]*clip-path: inset\(50%\);/s)
    expect(css).not.toMatch(/\.ribbon-captionless[^{]*\{[^}]*display: none/s)
  })

  it('fixes the cell between groups once the captions are gone, after the snug rule', () => {
    const snug = css.indexOf(`${BAND}.ribbon-snug > .ribbon-sep {`)
    const bare = css.indexOf(`${BAND}.ribbon-captionless > .ribbon-sep {`)
    expect(snug).toBeGreaterThan(-1)
    // same weight: the later rule wins while both classes are on the band
    expect(bare).toBeGreaterThan(snug)
    expect(css.slice(bare)).toMatch(/^[^}]*flex: 0 0 1px;/s)
  })

  it("keeps the room of the highlight button's own ⌄ on the tight band", () => {
    const tight = css.indexOf(`${BAND}.ribbon-tight .rb-big:has(> .rb-big-icon) {`)
    const split = css.search(
      /\.ribbon-body\.ribbon-tight\s+\.rb-big\.rb-highlight-main:has\(> \.rb-big-icon\) \{[^}]*padding-right: 18px;/s,
    )
    expect(tight).toBeGreaterThan(-1)
    expect(split).toBeGreaterThan(tight)
  })

  it('never reaches the compact density, which has its own metrics', () => {
    const selectors = css.match(/[^{}]*\.ribbon-(?:tight|snug|captionless)[^{}]*\{/g) ?? []
    expect(selectors.length).toBeGreaterThan(5)
    for (const selector of selectors) expect(selector).toContain('.ribbon:not(.ribbon-compact)')
  })

  it('a button that is only its caption has no span for the captionless rule to hide', () => {
    const app = readFileSync(join(here, '../src/renderer/App.tsx'), 'utf8')
    // Clear / Apply redactions: bare text children, so they stay readable
    for (const key of ['redactClear', 'redactApply']) {
      expect(app).toMatch(new RegExp(`>\\s*\\{t\\('${key}'\\)\\}\\s*</button>`))
    }
  })
})
