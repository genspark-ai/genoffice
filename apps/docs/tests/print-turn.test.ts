/**
 * A document whose sections differ in orientation prints on one paper, its
 * landscape sheets turned onto it; a document of one orientation prints with
 * the same sheets and the same paper as before (genoffice#3250).
 */
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { PrintDialog } from '../src/renderer/components/PrintDialog'
import { planPrintTurns } from '../src/renderer/print-turn'

const P = { w: 816, h: 1056 }
const L = { w: 1056, h: 816 }

describe('planPrintTurns', () => {
  it('has nothing to print without a sheet', () => {
    expect(planPrintTurns([])).toBeNull()
  })

  it('leaves a document of one orientation on its first page as it is', () => {
    expect(planPrintTurns([P, P, P])).toEqual({ paper: P, turns: [null, null, null] })
    expect(planPrintTurns([L, L])).toEqual({ paper: L, turns: [null, null] })
    // another size of the same orientation is no reason to turn anything
    expect(planPrintTurns([P, { w: 794, h: 1123 }])?.turns).toEqual([null, null])
    expect(planPrintTurns([P, { w: 800, h: 800 }])).toEqual({ paper: P, turns: [null, null] })
  })

  it('turns the landscape sheets of a portrait document at full size', () => {
    expect(planPrintTurns([P, L, P])).toEqual({ paper: P, turns: [null, 1, null] })
  })

  it('states the paper portrait when the document opens on a landscape page', () => {
    expect(planPrintTurns([L, P, L])).toEqual({ paper: P, turns: [1, null, 1] })
  })

  it('fits a turned sheet that is longer than the paper', () => {
    const legal = { w: 1344, h: 816 }
    expect(planPrintTurns([P, legal])?.turns).toEqual([null, 1056 / 1344])
  })

  it('never enlarges a turned sheet', () => {
    expect(planPrintTurns([P, { w: 794, h: 559 }])?.turns).toEqual([null, 1])
  })

  it('leaves a landscape sheet too tall for the paper as it lies', () => {
    expect(planPrintTurns([P, { w: 1587, h: 1123 }])?.turns).toEqual([null, null])
  })
})

describe('print stylesheet', () => {
  it('turns a marked sheet counter-clockwise inside the print media block only', () => {
    const css = readFileSync(join(__dirname, '../src/renderer/styles.css'), 'utf8')
    const at = css.indexOf('.pv-page.pv-print-turn {')
    expect(at).toBeGreaterThan(css.indexOf('@media print {'))
    expect(css.indexOf('.pv-print-turn')).toBe(at + '.pv-page'.length)
    const rule = css.slice(at, css.indexOf('}', at))
    expect(rule).toMatch(/transform-origin: 0 0;/)
    expect(rule.replace(/\s+/g, ' ')).toContain(
      'transform: translateX(var(--pv-turn-dx, 0px)) translateY(calc(var(--page-w) * var(--pv-turn-scale, 1))) rotate(-90deg) scale(var(--pv-turn-scale, 1));',
    )
  })
})

describe('print dialog', () => {
  ;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true
  let root: Root | null = null
  let host: HTMLElement | null = null

  beforeEach(() => {
    vi.useFakeTimers()
    vi.stubGlobal(
      'ResizeObserver',
      class {
        observe(): void {}
        disconnect(): void {}
      },
    )
  })

  afterEach(() => {
    act(() => root?.unmount())
    document.body.innerHTML = ''
    root = null
    host = null
    vi.useRealTimers()
    vi.unstubAllGlobals()
  })

  /** Prints a document of the given sheets; what the print call saw */
  async function printSheets(sheets: { w: number; h: number }[]) {
    const preview = document.createElement('div')
    preview.className = 'pagination-preview'
    const pages = sheets.map(({ w, h }) => {
      const el = document.createElement('div')
      el.className = 'pv-page'
      el.style.width = `${w}px`
      el.style.height = `${h}px`
      Object.defineProperty(el, 'offsetWidth', { value: w })
      Object.defineProperty(el, 'offsetHeight', { value: h })
      preview.appendChild(el)
      return el
    })
    document.body.appendChild(preview)
    const before = pages.map((el) => el.outerHTML)
    let during: string[] = []
    const print = vi.fn(async (..._args: unknown[]) => {
      during = pages.map((el) => el.outerHTML)
      return { ok: true }
    })
    ;(window as unknown as { desktop: unknown }).desktop = { print, listPrinters: async () => [] }
    host = document.createElement('div')
    document.body.appendChild(host)
    root = createRoot(host)
    await act(async () => {
      root!.render(
        createElement(PrintDialog, { onClose: () => {}, setStatus: () => {}, editor: null }),
      )
    })
    await act(async () => {
      await vi.advanceTimersByTimeAsync(600)
    })
    const button = host.querySelector<HTMLButtonElement>('.modal-actions button.primary')!
    expect(button.disabled).toBe(false)
    await act(async () => {
      button.click()
      await vi.advanceTimersByTimeAsync(0)
    })
    return {
      before,
      during,
      after: pages.map((el) => el.outerHTML),
      paper: print.mock.calls[0]?.[2],
    }
  }

  it('prints a document of one orientation with the sheets and the paper it had', async () => {
    const r = await printSheets([L, L, L])
    expect(r.during).toEqual(r.before)
    expect(r.after).toEqual(r.before)
    expect(r.paper).toEqual({ widthTwips: 1056 * 15, heightTwips: 816 * 15 })
  })

  it('marks the landscape sheets of a mixed document for the print and clears them after', async () => {
    const r = await printSheets([P, L, { w: 1344, h: 816 }, P])
    const turned = r.during.map((html) => html.includes('pv-print-turn'))
    expect(turned).toEqual([false, true, true, false])
    expect(r.during[1]).not.toContain('--pv-turn-scale')
    expect(r.during[1]).not.toContain('--pv-turn-dx')
    expect(r.during[2]).toContain(`--pv-turn-scale: ${1056 / 1344}`)
    expect(r.during[2]).toContain(`--pv-turn-dx: ${(816 - 816 * (1056 / 1344)) / 2}px`)
    expect(r.paper).toEqual({ widthTwips: 816 * 15, heightTwips: 1056 * 15 })
    expect(r.after).toEqual(r.before)
  })

  it('a mixed document that opens on a landscape page prints on the paper stated portrait', async () => {
    const r = await printSheets([L, P])
    expect(r.during.map((html) => html.includes('pv-print-turn'))).toEqual([true, false])
    expect(r.paper).toEqual({ widthTwips: 816 * 15, heightTwips: 1056 * 15 })
  })
})
