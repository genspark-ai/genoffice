import { act, createElement, type ReactElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'

// drawing a slide needs a canvas
vi.mock('../src/renderer/SlideThumb', () => ({ SlideThumb: () => null }))

import { ActionSettingsDialog } from '../src/renderer/components/ActionSettingsDialog'
import { ExportVideoDialog } from '../src/renderer/components/ExportVideoDialog'
import { PropertiesDialog, RenameDialog } from '../src/renderer/components/FileToolsDialogs'
import { GridOptionsDialog } from '../src/renderer/components/GridOptionsDialog'
import { LinkDialog } from '../src/renderer/components/InsertDialogs'
import { SetUpShowDialog } from '../src/renderer/components/SetUpShowDialog'
import {
  CellMarginsDialog,
  ColumnsDialog,
  FontDialog,
  ParagraphDialog,
  SplitCellsDialog,
} from '../src/renderer/components/TextDialogs'
import { ViewZoomDialog } from '../src/renderer/components/ViewZoomDialog'
import { fieldReason, fieldReasons, wrongNumber } from '../src/renderer/field-reason'
import { t } from '../src/renderer/i18n/locale'
import { slideRangeReason } from '../src/renderer/show-setup'
import {
  fontFieldsWrong,
  paragraphFieldsWrong,
  type FontDialogValues,
  type ParagraphDialogPatch,
  type ParagraphDialogValues,
} from '../src/renderer/text-dialogs'

;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true

const between = (min: string | number, max: string | number) =>
  t('ribbonFieldBetween', { min, max })
const range = (min: string | number, max: string | number) => t('ribbonFieldRange', { min, max })
const pt = t('paneFormatPt')
const whole = (min: number, max: number) => t('ribbonFieldWhole', { min, max })

const FONT: FontDialogValues = {
  family: 'Calibri',
  asianFamily: '',
  style: 'regular',
  size: '18',
  color: '#000000',
  underlineStyle: 'none',
  underlineColor: '',
  strike: 'none',
  offset: '0',
  cap: 'none',
  spacing: 'normal',
  spacingBy: '',
  kerning: false,
  kernFrom: '12',
}
const PARA: ParagraphDialogValues = {
  align: 'left',
  beforeTextEmu: 0,
  special: 'none',
  byEmu: 0,
  before: '0',
  after: '0',
  line: 'single',
  at: '',
}

describe('the sentence', () => {
  it('says what to enter for text and a blank, and the limits for a number out of range', () => {
    const limits = { min: 1, max: 75, whole: true }
    expect(fieldReason(t, null, limits)).toBe(range(1, 75))
    expect(fieldReason(t, 76, limits)).toBe(between(1, 75))
    expect(fieldReason(t, 0, limits)).toBe(between(1, 75))
    expect(fieldReason(t, 1.5, limits)).toBe(whole(1, 75))
    expect(fieldReason(t, -1, { min: 0 }, (n) => `${n} cm`)).toBe(
      t('ribbonFieldMin', { min: '0 cm' }),
    )
    expect(new Set(fieldReasons(t, limits))).toEqual(
      new Set([range(1, 75), between(1, 75), whole(1, 75)]),
    )
  })

  it('a field left as it opened is never wrong, also blank for values that differ', () => {
    const limits = { min: 1, max: 10 }
    expect(wrongNumber('', '', limits)).toBe(false)
    expect(wrongNumber('99', '99', limits)).toBe(false)
    expect(wrongNumber('', '5', limits)).toBe(true)
    expect(wrongNumber('5,5', '5', limits)).toBe(false)
  })

  it('a range of slides: the end that is wrong, or that they are crossed', () => {
    const say = (from: string, to: string) => slideRangeReason(t, from, to, 5)
    expect(say('2', '4')).toBeNull()
    expect(say('99', '5')).toEqual({ end: 'from', reason: between(1, 5) })
    expect(say('1', '')).toEqual({ end: 'to', reason: range(1, 5) })
    expect(say('x', '99')).toEqual({ end: 'from', reason: range(1, 5) })
    expect(say('1.5', '2')).toEqual({ end: 'from', reason: whole(1, 5) })
    expect(say('4', '2')).toEqual({ end: 'from', reason: t('ribbonFieldFromTo') })
  })
})

describe('the fields of Font and Paragraph', () => {
  it('Font: each number has its limits, one not in use is not wrong', () => {
    const wrong = (over: Partial<FontDialogValues>, from: Partial<FontDialogValues> = {}) =>
      Object.entries(fontFieldsWrong({ ...FONT, ...from }, { ...FONT, ...from, ...over }))
        .filter(([, w]) => w)
        .map(([key]) => key)
    expect(wrong({})).toEqual([])
    for (const size of ['0', '4001', '', 'x']) expect(wrong({ size })).toEqual(['size'])
    expect(wrong({ size: '4000', offset: '-100' })).toEqual([])
    expect(wrong({ offset: '101' })).toEqual(['offset'])
    expect(wrong({ spacing: 'expanded', spacingBy: '-1' })).toEqual(['spacingBy'])
    expect(wrong({ spacing: 'expanded', spacingBy: '' })).toEqual(['spacingBy'])
    expect(wrong({ spacing: 'normal', spacingBy: 'x' })).toEqual([])
    expect(wrong({ kerning: true, kernFrom: '1001' })).toEqual(['kernFrom'])
    expect(wrong({ kerning: false, kernFrom: '1001' })).toEqual([])
    // text of several sizes opens blank
    expect(wrong({}, { size: '', offset: '', spacing: '', kerning: '', kernFrom: '' })).toEqual([])
  })

  it('Paragraph: indents, points and lines; a hanging line counts both indents', () => {
    const wrong = (over: Partial<ParagraphDialogValues>, from: ParagraphDialogValues = PARA) =>
      Object.entries(paragraphFieldsWrong(from, { ...from, ...over }))
        .filter(([, w]) => w)
        .map(([key]) => key)
    expect(wrong({})).toEqual([])
    expect(wrong({ beforeTextEmu: -1 })).toEqual(['beforeText'])
    expect(wrong({ beforeTextEmu: NaN })).toEqual(['beforeText'])
    expect(wrong({ beforeTextEmu: 51206401 })).toEqual(['beforeText'])
    expect(wrong({ beforeTextEmu: 51206400, special: 'firstLine', byEmu: 51206400 })).toEqual([])
    expect(wrong({ beforeTextEmu: 51206400, special: 'hanging', byEmu: 1 })).toEqual(['by'])
    expect(wrong({ special: 'none', byEmu: NaN })).toEqual([])
    for (const before of ['-1', '1585', '', 'x']) expect(wrong({ before })).toEqual(['before'])
    expect(wrong({ after: '1584' })).toEqual([])
    expect(wrong({ line: 'multiple', at: '9.99' })).toEqual([])
    for (const at of ['0', '10', '']) expect(wrong({ line: 'multiple', at })).toEqual(['at'])
    expect(wrong({ line: 'exactly', at: '1585' })).toEqual(['at'])
    expect(wrong({ line: 'double', at: 'x' })).toEqual([])
    const mixed: ParagraphDialogValues = {
      ...PARA,
      beforeTextEmu: null,
      special: '',
      byEmu: null,
      before: '',
      line: '',
    }
    expect(wrong({}, mixed)).toEqual([])
    // the file's two values take all three fields
    expect(wrong({ special: 'none' }, mixed)).toEqual(['beforeText'])
    expect(wrong({ special: 'hanging' }, mixed)).toEqual(['beforeText', 'by'])
    expect(wrong({ special: 'hanging', beforeTextEmu: 0, byEmu: 9 }, mixed)).toEqual([])
  })
})

describe('in the dialogs', () => {
  let root: Root
  let host: HTMLElement
  beforeEach(() => {
    host = document.body.appendChild(document.createElement('div'))
    root = createRoot(host)
    ;(window as unknown as { slidesApi: unknown }).slidesApi = {
      getShowTiming: async () => ({ advanceMs: null, narrationIds: [] }),
    }
  })
  afterEach(() => {
    act(() => root.unmount())
    host.remove()
  })
  const show = (element: ReactElement) => act(async () => root.render(element))
  const type = (input: HTMLInputElement, value: string) =>
    act(async () => {
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(input, value)
      input.dispatchEvent(new Event('input', { bubbles: true }))
    })
  const click = (el: Element) => act(async () => (el as HTMLElement).click())
  const numbers = () => [...host.querySelectorAll<HTMLInputElement>('.spin-field input')]
  const ok = () => host.querySelector<HTMLButtonElement>('.modal-actions .primary')!
  const none = () => {}
  /** the one sentence on show, checked to be named by `field`, which is marked */
  const said = (field: HTMLInputElement) => {
    const alerts = [...host.querySelectorAll('[role="alert"]')]
    expect(alerts).toHaveLength(1)
    expect(field.getAttribute('aria-invalid')).toBe('true')
    expect(field.getAttribute('aria-describedby')).toBe(alerts[0]!.id)
    expect(ok().disabled).toBe(true)
    return alerts[0]!.textContent
  }
  const quiet = () => {
    expect(host.querySelector('[role="alert"]')).toBeNull()
    expect(host.querySelector('[aria-invalid="true"]')).toBeNull()
    expect(ok().disabled).toBe(false)
  }

  it('Split Cells: one sentence at a time, both fields marked', async () => {
    await show(createElement(SplitCellsDialog, { onApply: none, onClose: none }))
    const [cols, rows] = numbers()
    quiet()
    await type(rows!, '0')
    expect(said(rows!)).toBe(between(1, 75))
    await type(cols!, '')
    expect(said(cols!)).toBe(range(1, 75))
    expect(rows!.getAttribute('aria-invalid')).toBe('true')
    await type(cols!, '2')
    await type(rows!, '1.5')
    expect(said(rows!)).toBe(whole(1, 75))
    await type(rows!, '75')
    quiet()
  })

  it('Columns: the count has its limits, the gap may not be negative', async () => {
    const initial = { count: 1, gapEmu: 0 }
    await show(createElement(ColumnsDialog, { initial, onApply: none, onClose: none }))
    const [count, gap] = numbers()
    await type(count!, '17')
    expect(said(count!)).toBe(between(1, 16))
    await type(count!, '2')
    for (const text of ['-1', 'x', '']) {
      await type(gap!, text)
      expect(said(gap!)).toMatch(/0/)
    }
    await type(gap!, '1')
    quiet()
  })

  it('Cell Text Layout: about the first margin that is wrong', async () => {
    const margins = { l: 0, r: 0, t: 0, b: 0 }
    const initial = { margins, anchor: 'top', centered: false, vert: 'horz' } as const
    await show(createElement(CellMarginsDialog, { initial, onApply: none, onClose: none }))
    const [left, right] = numbers()
    await type(right!, '-1')
    said(right!)
    await type(left!, 'x')
    said(left!)
    await type(left!, '0')
    await type(right!, '')
    quiet()
  })

  it('Paragraph: a wrong spacing is no longer dropped without a word', async () => {
    const onApply = vi.fn()
    await show(createElement(ParagraphDialog, { initial: PARA, onApply, onClose: none }))
    const [, , before, after] = numbers()
    await type(before!, '2000')
    expect(said(before!)).toBe(between(`0 ${pt}`, `1584 ${pt}`))
    await click(ok())
    expect(onApply).not.toHaveBeenCalled()
    await type(before!, '6')
    await type(after!, 'x')
    expect(said(after!)).toBe(range(`0 ${pt}`, `1584 ${pt}`))
    await type(after!, '0')
    quiet()
    await click(ok())
    expect(onApply).toHaveBeenCalledWith({ spaceBeforePt: 6 })
  })

  it('Font: the size and the offset, each in its group', async () => {
    await show(createElement(FontDialog, { initial: FONT, onApply: none, onClose: none }))
    const [size, offset] = numbers()
    await type(size!, '4001')
    expect(said(size!)).toBe(between(1, 4000))
    await type(size!, '18')
    await type(offset!, '101%')
    expect(said(offset!)).toBe(between('-100%', '100%'))
    await type(offset!, '0')
    quiet()
  })

  it('Font: Expanded starts at 1 pt instead of a blank that is wrong', async () => {
    const onApply = vi.fn()
    await show(createElement(FontDialog, { initial: FONT, onApply, onClose: none }))
    await click(host.querySelectorAll('[role="tab"]')[1]!)
    await click(host.querySelectorAll('[role="tabpanel"]')[1]!.querySelector('.gs-dd-btn')!)
    await click(host.querySelector('[role="option"][data-value="expanded"]')!)
    quiet()
    await click(ok())
    expect(onApply).toHaveBeenCalledWith({ letterSpacingPt: 1 })
  })

  it('Paragraph: Special picked over indents that differ asks for Before text', async () => {
    const onApply = vi.fn()
    const initial: ParagraphDialogValues = { ...PARA, beforeTextEmu: null, special: '', byEmu: 0 }
    await show(createElement(ParagraphDialog, { initial, onApply, onClose: none }))
    quiet()
    await click(host.querySelectorAll('.gs-dd-btn')[1]!)
    await click(host.querySelector('[role="option"][data-value="hanging"]')!)
    const [beforeText, by] = numbers()
    expect(said(beforeText!)).toMatch(/0/)
    await type(beforeText!, '0')
    await type(by!, '1')
    quiet()
    await click(ok())
    const patch = onApply.mock.calls[0]![0] as ParagraphDialogPatch
    expect(patch.marLEmu).toBeGreaterThan(0)
    expect(patch.indentEmu).toBe(-patch.marLEmu!)
  })

  it('Font: OK leads to a wrong value on the other tab', async () => {
    const onApply = vi.fn()
    await show(createElement(FontDialog, { initial: FONT, onApply, onClose: none }))
    const [size] = numbers()
    await type(size!, '')
    expect(ok().disabled).toBe(true)
    const tabs = host.querySelectorAll('[role="tab"]')
    await click(tabs[1]!)
    expect(ok().disabled).toBe(false)
    await click(ok())
    expect(onApply).not.toHaveBeenCalled()
    expect(tabs[0]!.getAttribute('aria-selected')).toBe('true')
    expect(document.activeElement).toBe(size)
    expect(said(size!)).toBe(range(1, 4000))
  })

  it('Zoom, Grid Options and Set Up Show', async () => {
    await show(
      createElement(ViewZoomDialog, { zoom: 1, fitted: false, onApply: none, onClose: none }),
    )
    await type(numbers()[0]!, '401')
    expect(said(numbers()[0]!)).toBe(between(10, 400))
    await type(numbers()[0]!, 'x')
    expect(said(numbers()[0]!)).toBe(range(10, 400))
    await type(numbers()[0]!, '400')
    quiet()

    const options = {
      snapToGrid: false,
      showGrid: false,
      showGuides: false,
      smartGuides: true,
      gridSpacingEmu: 76200,
    }
    await show(createElement(GridOptionsDialog, { options, onApply: none, onClose: none }))
    await type(numbers()[0]!, '99')
    expect(said(numbers()[0]!)).toMatch(/2|5\.08/)

    const initial = {
      loop: false,
      showNarration: true,
      showAnimation: true,
      useTimings: true,
      range: { start: 1, end: 5 },
      customShow: null,
      type: 'speaker' as const,
    }
    const props = { initial, slideCount: 5, customShows: [], onApply: none, onClose: none }
    await show(createElement(SetUpShowDialog, props))
    const [from, to] = numbers()
    await type(to!, '99')
    expect(said(to!)).toBe(between(1, 5))
    await type(to!, '2')
    await type(from!, '4')
    expect(said(from!)).toBe(t('ribbonFieldFromTo'))
    await type(from!, '1')
    quiet()
  })

  it('Export as Video does not change the seconds typed, it says what they may be', async () => {
    const run = vi.fn(() => new Promise<never>(() => {}))
    await show(createElement(ExportVideoDialog, { slideCount: 1, run, onClose: none }))
    await type(numbers()[0]!, '601')
    expect(said(numbers()[0]!)).toBe(between(1, 600))
    await click(ok())
    expect(run).not.toHaveBeenCalled()
    await type(numbers()[0]!, '')
    expect(said(numbers()[0]!)).toBe(range(1, 600))
    await type(numbers()[0]!, '600')
    quiet()
  })

  it('an address: said once the field was emptied, not when it opens empty', async () => {
    await show(
      createElement(LinkDialog, {
        initial: null,
        slideCount: 1,
        currentSlide: 0,
        onApply: none,
        onClose: none,
      }),
    )
    const url = host.querySelector<HTMLInputElement>('input[type="text"]')!
    expect(host.querySelector('[role="alert"]')).toBeNull()
    await type(url, '')
    expect(said(url)).toBe(t('ribbonFieldAddress'))
    await type(url, 'https://example.com')
    quiet()

    const initial = { click: { link: { kind: 'url', url: 'https://a.b' } }, hover: null }
    await show(
      createElement(ActionSettingsDialog, {
        initial: initial as never,
        slideCount: 1,
        currentSlide: 0,
        customShows: [],
        onApply: none,
        onClose: none,
      }),
    )
    const address = host.querySelector<HTMLInputElement>('input.dlg-input')!
    await type(address, '')
    expect(said(address)).toBe(t('ribbonFieldAddress'))
  })

  it('an address left as https://: OK says so and goes to it, on the other tab too', async () => {
    const onApply = vi.fn()
    const props = { slideCount: 1, currentSlide: 0, onApply, onClose: none }
    await show(createElement(LinkDialog, { ...props, initial: null }))
    quiet()
    await click(ok())
    const url = host.querySelector<HTMLInputElement>('input[type="text"]')!
    expect(said(url)).toBe(t('ribbonFieldAddress'))
    expect(document.activeElement).toBe(url)

    const initial = { click: { link: { kind: 'url', url: 'https://' } }, hover: null }
    await show(
      createElement(ActionSettingsDialog, { ...props, initial: initial as never, customShows: [] }),
    )
    const tabs = host.querySelectorAll('[role="tab"]')
    await click(tabs[1]!)
    quiet()
    await click(ok())
    expect(tabs[0]!.getAttribute('aria-selected')).toBe('true')
    const address = host.querySelector<HTMLInputElement>('input.dlg-input')!
    expect(said(address)).toBe(t('ribbonFieldAddress'))
    expect(document.activeElement).toBe(address)
    expect(onApply).not.toHaveBeenCalled()
  })

  it('Properties: a custom number that is none; an empty one only waits', async () => {
    await show(
      createElement(PropertiesDialog, {
        props: { core: {}, app: {}, custom: [], contents: { fonts: [], themes: [], titles: [] } },
        fileName: 'a.pptx',
        slideCount: 1,
        hiddenCount: 0,
        onApply: none,
        onClose: none,
      } as never),
    )
    await click(host.querySelectorAll('[role="tab"]')[4]!)
    await click(host.querySelector('.props-custom .gs-dd-btn')!)
    await click(host.querySelector('[role="option"][data-value="number"]')!)
    const value = host.querySelector<HTMLInputElement>('input[name="custom-value"]')!
    await type(value, 'x')
    const alert = host.querySelector('[role="alert"]')!
    expect(alert.textContent).toBe(t('ribbonFieldNumber'))
    expect(value.getAttribute('aria-describedby')).toBe(alert.id)
    await type(value, '')
    expect(host.querySelector('[role="alert"]')).toBeNull()
  })

  it('Rename: a refused name is not tried again until it is changed', async () => {
    const onRename = vi.fn(async () => ({ ok: false as const, error: 'exists' as const }))
    await show(createElement(RenameDialog, { name: 'deck', onRename, onClose: none }))
    const name = host.querySelector<HTMLInputElement>('input[name="file-name"]')!
    expect(ok().disabled).toBe(false)
    await click(ok())
    expect(said(name)).toBe(t('appFileRenameExists'))
    await act(
      async () =>
        void name.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true })),
    )
    expect(onRename).toHaveBeenCalledTimes(1)
    await type(name, 'other')
    quiet()
  })

  it('Rename: a move that failed for another reason can be tried again', async () => {
    const onRename = vi.fn(async () => ({ ok: false as const, error: 'failed' as const }))
    await show(createElement(RenameDialog, { name: 'deck', onRename, onClose: none }))
    await click(ok())
    expect(host.querySelector('[role="alert"]')!.textContent).toBe(t('appFileMoveFailed'))
    expect(ok().disabled).toBe(false)
  })
})
