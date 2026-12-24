// @vitest-environment jsdom
import { describe, expect, it } from 'vitest'
import {
  FIT_ATTR,
  FIT_HIDDEN_ATTR,
  FIT_KEEP_ATTR,
  fitOrder,
  fitRibbonGroups,
} from '../src/ribbon-group-fit'

interface Spec {
  id: string
  /** big buttons that keep their size, and those that may become rows */
  big?: number
  rows?: number
  gallery?: { cards: number; least: number }
  keep?: boolean
}

/// jsdom lays nothing out, so widths follow the steps as the stylesheet would:
/// a big button is 60, a labelled row 30, a bare one 10, a fold button 50, a card 40.
function band(clientWidth: number, specs: Spec[]) {
  const root = document.createElement('div')
  const size = { clientWidth }
  const groups = specs.map((spec) => {
    const group = document.createElement('div')
    group.className = 'ribbon-group'
    group.dataset.ribbonGroup = spec.id
    if (spec.keep) group.setAttribute(FIT_KEEP_ATTR, '')
    const items = document.createElement('div')
    items.className = 'ribbon-group-items'
    const add = (parent: HTMLElement, row = false) => {
      const button = document.createElement('button')
      if (row) button.setAttribute('data-fit-row', '')
      parent.append(button)
      return button
    }
    for (let i = 0; i < (spec.big ?? 0); i++) add(items)
    for (let i = 0; i < (spec.rows ?? 0); i++) add(items, true)
    if (spec.gallery) {
      const cards = document.createElement('div')
      cards.dataset.fitGallery = String(spec.gallery.least)
      for (let i = 0; i < spec.gallery.cards; i++) add(cards)
      items.append(cards)
    }
    group.append(items)
    root.append(group)
    const width = () => {
      const step = group.getAttribute(FIT_ATTR)
      if (step === 'fold') return 50
      const row = step === 'icons' ? 10 : step === 'rows' ? 30 : 60
      const cards = [...items.querySelectorAll('[data-fit-gallery] > button')]
      return (
        60 * (spec.big ?? 0) +
        row * (spec.rows ?? 0) +
        40 * cards.filter((card) => !card.hasAttribute(FIT_HIDDEN_ATTR)).length
      )
    }
    Object.defineProperty(group, 'offsetWidth', { get: width })
    return { group, width }
  })
  Object.defineProperty(root, 'clientWidth', { get: () => size.clientWidth })
  Object.defineProperty(root, 'scrollWidth', {
    get: () => groups.reduce((sum, { width }) => sum + width(), 0) - 20 * root.classList.length,
  })
  const steps = () => groups.map(({ group }) => group.getAttribute(FIT_ATTR) ?? '-').join(' ')
  return { root, size, steps, groups }
}

const TWO: Spec[] = [
  { id: 'a', big: 1, rows: 2 },
  { id: 'b', big: 1, rows: 2 },
]

describe('fitRibbonGroups', () => {
  it('changes nothing while the band fits', () => {
    const b = band(360, TWO)
    fitRibbonGroups(b.root, { spacing: ['tight'] })
    expect([b.steps(), b.root.className]).toEqual(['- -', ''])
  })

  it('takes spacing first, then one group at a time from the right', () => {
    const b = band(340, TWO)
    fitRibbonGroups(b.root, { spacing: ['tight', 'snug'] })
    expect([b.steps(), b.root.className]).toEqual(['- -', 'tight'])
    b.size.clientWidth = 300
    fitRibbonGroups(b.root)
    expect(b.steps()).toBe('- rows')
  })

  it("follows the tab's own order", () => {
    const b = band(300, TWO)
    fitRibbonGroups(b.root, { order: fitOrder('a', 'b') })
    expect(b.steps()).toBe('rows -')
  })

  it('goes rows, icons, fold as the window narrows, and gives it all back', () => {
    const b = band(240, TWO)
    const seen = [240, 200, 160, 130, 100].map((width) => {
      b.size.clientWidth = width
      fitRibbonGroups(b.root)
      return b.steps()
    })
    expect(seen).toEqual(['rows rows', 'rows icons', 'icons icons', 'icons fold', 'fold fold'])
    b.size.clientWidth = 360
    fitRibbonGroups(b.root)
    expect(b.steps()).toBe('- -')
  })

  it('leaves a lone small row its name', () => {
    const b = band(70, [{ id: 'a', big: 1, rows: 1 }])
    fitRibbonGroups(b.root, {
      order: [
        ['a', 'rows'],
        ['a', 'icons'],
      ],
    })
    expect(b.steps()).toBe('fold')
    b.size.clientWidth = 90
    fitRibbonGroups(b.root)
    expect(b.steps()).toBe('rows')
  })

  it('never folds a single command, or a group that has to stay open', () => {
    const b = band(10, [
      { id: 'one', big: 1 },
      { id: 'kept', big: 2, keep: true },
      { id: 'c', big: 2 },
    ])
    fitRibbonGroups(b.root)
    expect(b.steps()).toBe('- - fold')
  })

  it('shows fewer gallery cards before anything else gives, and keeps the current one', () => {
    const b = band(180, [{ id: 'g', big: 1, gallery: { cards: 5, least: 2 } }])
    const cards = [...b.root.querySelectorAll('[data-fit-gallery] > button')]
    cards[4]!.classList.add('active')
    fitRibbonGroups(b.root, { spacing: ['tight'] })
    expect(cards.map((card) => card.hasAttribute(FIT_HIDDEN_ATTR))).toEqual([
      false,
      false,
      true,
      true,
      false,
    ])
    expect([b.steps(), b.root.className]).toEqual(['-', ''])
  })

  it('takes no step in the compact density', () => {
    const b = band(100, TWO)
    fitRibbonGroups(b.root)
    fitRibbonGroups(b.root, { compact: true, spacing: ['tight'] })
    expect([b.steps(), b.root.className]).toEqual(['- -', ''])
  })
})
