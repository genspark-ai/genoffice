import { t } from '../src/renderer/i18n/locale'
import { en as ribbonEn } from '../src/renderer/i18n/ribbon/en'
import { describe, expect, it } from 'vitest'
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, vi } from 'vitest'
import {
  CELL_MARGIN_PRESETS,
  cellMarginPresetOf,
  cellMarginsOf,
} from '../src/renderer/table-actions'
import { CellMarginsDialog } from '../src/renderer/components/TextDialogs'
import { fieldLabel } from '@genoffice/ui'

const IN = 914400
const px = (emu: number, scale = 1) => (emu / IN) * 96 * scale
const cell = (l: number, r: number, t: number, b: number, scale = 1) => ({
  text: { insets: { l: px(l, scale), r: px(r, scale), t: px(t, scale), b: px(b, scale) } },
})

describe('Cell Margins presets', () => {
  it('are Normal, None, Narrow and Wide; Normal states no margins at all', () => {
    expect(CELL_MARGIN_PRESETS.map((p) => p.key)).toEqual(['normal', 'none', 'narrow', 'wide'])
    expect(CELL_MARGIN_PRESETS.map((p) => p.margins?.l ?? null)).toEqual([null, 0, 45720, 137160])
    for (const p of CELL_MARGIN_PRESETS.slice(1)) {
      const m = p.margins!
      expect(new Set([m.l, m.r, m.t, m.b]).size).toBe(1)
    }
  })

  it('the preset shown is the one every targeted cell is on, at any view scale', () => {
    const normal = cell(91440, 91440, 45720, 45720)
    expect(cellMarginPresetOf([normal, normal], 1)).toBe('normal')
    expect(cellMarginPresetOf([cell(0, 0, 0, 0)], 1)).toBe('none')
    expect(cellMarginPresetOf([cell(45720, 45720, 45720, 45720, 1.5)], 1.5)).toBe('narrow')
    expect(cellMarginPresetOf([cell(137160, 137160, 137160, 137160)], 1)).toBe('wide')
    // cells that differ, custom margins, and no cells at all show no preset
    expect(cellMarginPresetOf([normal, cell(0, 0, 0, 0)], 1)).toBeNull()
    expect(cellMarginPresetOf([cell(91440, 91440, 91440, 91440)], 1)).toBeNull()
    expect(cellMarginPresetOf([], 1)).toBeNull()
  })
})

describe('the margins Custom Margins opens with', () => {
  it('are each side in EMU where the cells agree, and null where they differ', () => {
    const a = cell(91440, 91440, 45720, 45720, 1.3)
    const b = cell(91440, 0, 45720, 137160, 1.3)
    expect(cellMarginsOf([a], 1.3)).toEqual({ l: 91440, r: 91440, t: 45720, b: 45720 })
    expect(cellMarginsOf([a, b], 1.3)).toEqual({ l: 91440, r: null, t: 45720, b: null })
    expect(cellMarginsOf([], 1)).toEqual({ l: null, r: null, t: null, b: null })
  })
})

describe('the Cell Text Layout dialog (Custom Margins…)', () => {
  const roots: Array<{ root: Root; container: HTMLElement }> = []
  afterEach(() => {
    for (const { root, container } of roots.splice(0)) {
      act(() => root.unmount())
      container.remove()
    }
  })
  const open = (
    margins: Record<'l' | 'r' | 't' | 'b', number | null>,
    body: {
      anchor: 'top' | 'middle' | 'bottom' | null
      centered: boolean | null
      vert: 'horz' | 'vert' | null
    } = { anchor: 'top', centered: false, vert: 'horz' },
  ) => {
    const onApply = vi.fn()
    const container = document.createElement('div')
    document.body.appendChild(container)
    const root = createRoot(container)
    act(() =>
      root.render(
        createElement(CellMarginsDialog, {
          initial: { margins, ...body },
          onApply,
          onClose: vi.fn(),
        }),
      ),
    )
    roots.push({ root, container })
    const inputs = [...container.querySelectorAll<HTMLInputElement>('.modal input')]
    const lists = [...container.querySelectorAll<HTMLButtonElement>('.modal .gs-dd-btn')]
    const ok = container.querySelector<HTMLButtonElement>('.modal-actions button.primary')!
    const type = (field: HTMLInputElement, value: string) =>
      act(() => {
        const proto = window.HTMLInputElement.prototype
        Object.getOwnPropertyDescriptor(proto, 'value')!.set!.call(field, value)
        field.dispatchEvent(new Event('input', { bubbles: true }))
      })
    /** what a list offers, read with the list open */
    const optionsOf = (list: HTMLButtonElement) => {
      act(() => list.click())
      const options = [...list.parentElement!.querySelectorAll<HTMLElement>('[role="option"]')]
      const read = options.map((o) => ({ value: o.dataset.value, label: o.textContent }))
      act(() => list.click())
      return read
    }
    const pick = (list: HTMLButtonElement, value: string) => {
      act(() => list.click())
      act(() =>
        list
          .parentElement!.querySelector<HTMLElement>(`[role="option"][data-value="${value}"]`)!
          .click(),
      )
    }
    return { onApply, inputs, lists, ok, type, pick, optionsOf, container }
  }

  it("has PowerPoint's title, sections and fields, opened on the cells' values", () => {
    const { inputs, lists, optionsOf, container } = open({ l: 91440, r: null, t: 45720, b: null })
    expect(container.querySelector('h2')!.textContent).toBe(t('ribbonCellTextLayout'))
    expect([...container.querySelectorAll('h3')].map((l) => l.textContent)).toEqual([
      t('ribbonCellTextLayoutGroup'),
      t('ribbonCellInternalMargin'),
    ])
    expect([...container.querySelectorAll('.dlg-label')].map((l) => l.textContent)).toEqual(
      (
        [
          'ribbonCellVAlign',
          'ribbonCellTextDir',
          'ribbonCellMarginLeft',
          'ribbonCellMarginRight',
          'ribbonCellMarginTop',
          'ribbonCellMarginBottom',
        ] as const
      ).map((key) => fieldLabel(t(key))),
    )
    expect(lists.map((l) => l.dataset.value)).toEqual(['top', 'horz'])
    const [anchors, directions] = lists.map(optionsOf)
    // PowerPoint's six alignments and five directions, in its order
    expect(anchors!.map((o) => o.label)).toEqual(
      (
        [
          'paneVAlignTop',
          'paneVAlignMiddle',
          'paneVAlignBottom',
          'ribbonCellVAlignTopCtr',
          'ribbonCellVAlignMiddleCtr',
          'ribbonCellVAlignBottomCtr',
        ] as const
      ).map((key) => t(key)),
    )
    expect([
      ribbonEn.ribbonCellVAlignTopCtr,
      ribbonEn.ribbonCellVAlignMiddleCtr,
      ribbonEn.ribbonCellVAlignBottomCtr,
    ]).toEqual(['Top Centered', 'Middle Centered', 'Bottom Centered'])
    expect(anchors!.map((o) => o.value)).toEqual([
      'top',
      'middle',
      'bottom',
      'top-ctr',
      'middle-ctr',
      'bottom-ctr',
    ])
    expect(directions!.map((o) => o.label)).toEqual(
      (
        [
          'paneTextDirH',
          'paneTextDirRot270',
          'paneTextDirV',
          'paneTextDirRot90',
          'paneTextDirStacked',
        ] as const
      ).map((key) => t(key)),
    )
    expect(directions!.map((o) => o.value)).toEqual([
      'horz',
      'vert270',
      'eaVert',
      'vert',
      'wordArtVert',
    ])
    // the names PowerPoint shows
    expect([
      ribbonEn.ribbonCellTextLayout,
      ribbonEn.ribbonCellTextLayoutGroup,
      ribbonEn.ribbonCellInternalMargin,
      ribbonEn.ribbonCellVAlign,
      ribbonEn.ribbonCellTextDir,
      ribbonEn.ribbonCellMarginLeft,
      ribbonEn.ribbonCellMarginRight,
      ribbonEn.ribbonCellMarginTop,
      ribbonEn.ribbonCellMarginBottom,
    ]).toEqual([
      'Cell Text Layout',
      'Text Layout',
      'Internal Margin',
      'Vertical Alignment:',
      'Text Direction:',
      'Left:',
      'Right:',
      'Top:',
      'Bottom:',
    ])
    expect(inputs).toHaveLength(4)
    expect(inputs.map((i) => i.value === '')).toEqual([false, true, false, true])
    expect(parseFloat(inputs[0]!.value)).toBeGreaterThan(0)
  })

  it('applies only what was changed: the sides typed, in EMU, and the lists picked', () => {
    const { inputs, lists, ok, type, pick, onApply } = open({
      l: 91440,
      r: null,
      t: 45720,
      b: null,
    })
    type(inputs[0]!, '0')
    type(inputs[2]!, '')
    act(() => ok.click())
    expect(onApply).toHaveBeenLastCalledWith({ margins: { l: 0 } })
    pick(lists[0]!, 'bottom')
    pick(lists[1]!, 'vert270')
    act(() => ok.click())
    expect(onApply).toHaveBeenLastCalledWith({
      margins: { l: 0 },
      anchor: 'bottom',
      centered: false,
      vert: 'vert270',
    })
  })

  it('a centred entry states the alignment and that it is centred; it opens on the one the cells have', () => {
    const { lists, ok, pick, onApply } = open(
      { l: 91440, r: 91440, t: 45720, b: 45720 },
      { anchor: 'middle', centered: true, vert: 'horz' },
    )
    expect(lists[0]!.dataset.value).toBe('middle-ctr')
    act(() => ok.click())
    expect(onApply).toHaveBeenLastCalledWith({})
    pick(lists[0]!, 'middle')
    act(() => ok.click())
    expect(onApply).toHaveBeenLastCalledWith({ anchor: 'middle', centered: false })
    pick(lists[0]!, 'top-ctr')
    act(() => ok.click())
    expect(onApply).toHaveBeenLastCalledWith({ anchor: 'top', centered: true })
  })

  it('left as it opened, OK changes nothing; cells that differ show a blank entry that is not applied', () => {
    const { lists, ok, onApply } = open(
      { l: 91440, r: 91440, t: 45720, b: 45720 },
      { anchor: null, centered: null, vert: null },
    )
    expect(lists.map((l) => l.dataset.value)).toEqual(['', ''])
    expect(lists.map((l) => l.textContent)).toEqual(['', ''])
    act(() => ok.click())
    expect(onApply).toHaveBeenCalledWith({})
  })

  it('holds OK on a margin it cannot read or a negative one', () => {
    const { inputs, ok, type, onApply } = open({ l: null, r: null, t: null, b: null })
    type(inputs[1]!, 'wide')
    expect(ok.disabled).toBe(true)
    expect(inputs[1]!.getAttribute('aria-invalid')).toBe('true')
    type(inputs[1]!, '-1')
    expect(ok.disabled).toBe(true)
    type(inputs[1]!, '0')
    expect(ok.disabled).toBe(false)
    act(() => ok.click())
    expect(onApply).toHaveBeenCalledWith({ margins: { r: 0 } })
  })
})
