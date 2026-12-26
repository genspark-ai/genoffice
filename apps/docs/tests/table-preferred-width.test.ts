import { Editor } from '@tiptap/core'
import { TextSelection } from '@tiptap/pm/state'
import { parseDocx, saveDocx } from '@genoffice/docx-engine'
import JSZip from 'jszip'
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import {
  applyTableValue,
  pickAutoFit,
  pickTableWidth,
  TablePropertiesDialog,
  tableValueOf,
  tableWidthValid,
  type TableValue,
} from '../src/renderer/components/TablePropertiesDialog'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { tblPrRestoreAttrs } from '../src/renderer/editor/prop-change-restore'
import { selectedTableWidthPx, setSelectedColumnWidth } from '../src/renderer/editor/table-sizing'

/** the text column: 9360 twips */
const SECTION = 624

const table = (tblW: string, layout = '', cols = [2000, 4000]) =>
  `<w:tbl><w:tblPr>${tblW}${layout}</w:tblPr>` +
  `<w:tblGrid>${cols.map((w) => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>` +
  `<w:tr>${cols
    .map(
      (w, i) =>
        `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>c${i}</w:t></w:r></w:p></w:tc>`,
    )
    .join('')}</w:tr></w:tbl>`
const FIXED = '<w:tblLayout w:type="fixed"/>'
const DXA = '<w:tblW w:w="6000" w:type="dxa"/>'
const PCT = '<w:tblW w:w="2500" w:type="pct"/>'
const AUTO = '<w:tblW w:w="0" w:type="auto"/>'
const FULL = '<w:tblW w:w="5000" w:type="pct"/>'

let editor: Editor
let parsed: Awaited<ReturnType<typeof parseDocx>>
afterEach(() => editor?.destroy())

async function open(xml: string) {
  parsed = await parseDocx(await buildDocx({ bodyXml: xml }))
  editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  editor.view.dispatch(
    editor.state.tr.setSelection(TextSelection.near(editor.state.doc.resolve(3))),
  )
}
const read = () =>
  tableValueOf(
    editor.getAttributes('docTable'),
    SECTION,
    selectedTableWidthPx(editor.state, SECTION),
  )
const documentXml = async (bytes: Uint8Array) =>
  (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string')
async function saved() {
  const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
  const xml = await documentXml(await saveDocx(parsed, plan.saveBlocks))
  return {
    xml,
    tblW: /<w:tblW [^>]*>/.exec(xml)?.[0],
    layout: /<w:tblLayout [^>]*>/.exec(xml)?.[0],
    grid: [...xml.matchAll(/<w:gridCol w:w="(\d+)"/g)].map((m) => Number(m[1])),
  }
}
type Touched = Parameters<typeof applyTableValue>[2]
const apply = (value: TableValue, ...touched: string[]) =>
  applyTableValue(editor, value, new Set(touched) as Touched, SECTION)
const inches = (n: number) => ({ on: true, inPct: false, cm: (n * 1440) / 567 })
const percent = (pct: number) => ({ on: true, inPct: true, pct })
/** edits the width as the dialog does */
const setWidth = (patch: Partial<TableValue['width']>) => {
  const value = read()
  apply(pickTableWidth(value, { ...value.width, ...patch }), 'width')
}

describe('table preferred width', () => {
  it('reads w:tblW in its own unit, with the AutoFit choice it goes with', async () => {
    await open(table(DXA, FIXED))
    expect(read()).toMatchObject({ width: { on: true, inPct: false }, autoFit: 'fixed' })
    expect(Math.round(read().width.cm * 567)).toBe(6000)
    editor.destroy()
    await open(table(DXA))
    expect(read()).toMatchObject({ width: { on: true, inPct: false }, autoFit: 'contents' })
    editor.destroy()
    await open(table(PCT))
    expect(read()).toMatchObject({ width: percent(50), autoFit: 'contents' })
    editor.destroy()
    await open(table(FULL))
    expect(read()).toMatchObject({ width: percent(100), autoFit: 'window' })
    editor.destroy()
    await open(table(AUTO))
    expect(read()).toMatchObject({ width: { on: false }, autoFit: 'contents' })
    expect(Math.round(read().width.cm * 567)).toBe(6000)
  })

  it.each([
    ['dxa', DXA, FIXED],
    ['dxa autofit', DXA, ''],
    ['pct', PCT, ''],
    ['full', FULL, ''],
    ['auto', AUTO, ''],
    ['auto fixed', AUTO, FIXED],
    ['absent', '', ''],
  ])('OK without a change leaves the document and its xml alone: %s', async (_, w, layout) => {
    const source = table(w, layout)
    await open(source)
    const before = editor.state.doc
    apply(read())
    expect(editor.state.doc).toBe(before)
    expect((await saved()).xml).toBe(await documentXml(await buildDocx({ bodyXml: source })))
    // the width it already has is no edit either
    setWidth({})
    expect(editor.state.doc.eq(before)).toBe(true)
  })

  it('a length on a fixed layout scales every column and stays fixed', async () => {
    await open(table(DXA, FIXED))
    setWidth(inches(2.5))
    expect(await saved()).toMatchObject({
      tblW: '<w:tblW w:w="3600" w:type="dxa"/>',
      layout: FIXED,
      grid: [1200, 2400],
    })
    expect(editor.view.dom.querySelector('table')!.style.width).toMatch(/^24\dpx$/)
    expect(read().autoFit).toBe('fixed')
  })

  it('percent is a share of the text column, on both layouts', async () => {
    for (const layout of [FIXED, '']) {
      await open(table(DXA, layout))
      setWidth(percent(50))
      const out = await saved()
      expect(out).toMatchObject({ tblW: PCT, grid: [1560, 3120] })
      expect(out.layout).toBe(layout || undefined)
      expect(editor.getAttributes('docTable')).toMatchObject({ widthPct: 50, widthPx: null })
      const style = editor.view.dom.querySelector('table')!.getAttribute('style')
      expect(style).toContain('* 0.5')
      const again = await parseDocx(
        await buildDocx({ bodyXml: /<w:tbl>.*<\/w:tbl>/s.exec(out.xml)![0] }),
      )
      expect(again.blocks[0]!.table!.preferredWidth).toEqual({ type: 'pct', pct: 50 })
      if (layout) editor.destroy()
    }
  })

  it('off writes auto and keeps the columns as they stand', async () => {
    await open(table(DXA, FIXED))
    setWidth({ on: false })
    expect(await saved()).toMatchObject({ tblW: AUTO, layout: FIXED, grid: [2000, 4000] })
    expect(read().width.on).toBe(false)
    editor.destroy()
    await open(table(FULL))
    setWidth({ on: false })
    expect(read().autoFit).toBe('contents')
    expect((await saved()).tblW).toBe(AUTO)
  })

  it('a column keeps its widest word when the layout autofits', async () => {
    const word = 'Supercalifragilisticexpialidocious'
    await open(table(DXA).replace('c0', word))
    setWidth(inches(2))
    const [first] = (await saved()).grid
    expect(first).toBeGreaterThan(2880 / 3 + 500)
    editor.destroy()
    await open(table(DXA, FIXED).replace('c0', word))
    setWidth(inches(2))
    expect((await saved()).grid).toEqual([960, 1920])
  })

  it('AutoFit and the width move together', async () => {
    await open(table(DXA, FIXED))
    const value = read()
    const window = pickAutoFit(value, 'window', false)
    expect(window).toMatchObject({ value: { width: percent(100) }, applyWidth: false })
    // a width other than 100% is no longer AutoFit Window
    expect(pickTableWidth(window.value, { ...window.value.width, pct: 60 }).autoFit).toBe(
      'contents',
    )
    expect(pickAutoFit(value, 'contents', false)).toMatchObject({
      value: { width: { on: false } },
      applyWidth: false,
    })
    expect(pickAutoFit(value, 'contents', true).applyWidth).toBe(true)
    expect(pickAutoFit(window.value, 'fixed', false)).toMatchObject({
      value: { width: { on: true, inPct: false } },
      applyWidth: false,
    })
    expect(pickTableWidth(value, { ...value.width, ...percent(100) }).autoFit).toBe('fixed')
  })

  it.each([
    ['contents', AUTO, 'autofit'],
    ['window', FULL, 'autofit'],
    ['fixed', DXA, 'fixed'],
  ] as const)('AutoFit %s on its own writes what it did before', async (mode, tblW, layout) => {
    await open(table(DXA))
    apply(pickAutoFit(read(), mode, false).value, 'autoFit')
    expect(await saved()).toMatchObject({ tblW, layout: `<w:tblLayout w:type="${layout}"/>` })
    expect(read().autoFit).toBe(mode)
  })

  it.each([
    ['contents', 'autofit'],
    ['fixed', 'fixed'],
  ] as const)('AutoFit %s together with a width writes both', async (mode, layout) => {
    await open(table(FULL))
    const value = pickAutoFit(read(), mode, false).value
    apply(pickTableWidth(value, { ...value.width, ...inches(3) }), 'autoFit', 'width')
    const out = await saved()
    expect(out).toMatchObject({
      tblW: '<w:tblW w:w="4320" w:type="dxa"/>',
      layout: `<w:tblLayout w:type="${layout}"/>`,
    })
    expect(out.grid.reduce((a, b) => a + b)).toBeCloseTo(4320, -1)
    expect(read().autoFit).toBe(mode)
  })

  it('one OK is one undo step, with the other fields in it', async () => {
    await open(table(DXA, FIXED))
    const before = editor.state.doc
    const value = pickAutoFit(read(), 'contents', false).value
    apply(
      { ...pickTableWidth(value, { ...value.width, ...percent(40) }), align: 'center' },
      'autoFit',
      'width',
      'align',
    )
    expect(editor.getAttributes('docTable')).toMatchObject({ tblAlign: 'center', widthPct: 40 })
    editor.commands.undo()
    expect(editor.state.doc.eq(before)).toBe(true)
    editor.commands.redo()
    expect((await saved()).tblW).toBe('<w:tblW w:w="2000" w:type="pct"/>')
  })

  it('an out of range width is refused and never applied', async () => {
    await open(table(DXA, FIXED))
    const { width } = read()
    for (const bad of [percent(0), percent(1000), inches(0), inches(22.1)]) {
      expect(tableWidthValid({ ...width, ...bad })).toBe(false)
      const before = editor.state.doc
      setWidth(bad)
      expect(editor.state.doc).toBe(before)
    }
    expect(tableWidthValid({ ...width, ...inches(22) })).toBe(true)
    expect(tableWidthValid({ ...width, ...percent(0), on: false })).toBe(true)
  })

  it('a table wider than the text column keeps its width in percent', async () => {
    await open(table(DXA, FIXED))
    setWidth(percent(120))
    expect(read().width).toMatchObject({ on: true, inPct: true, pct: 120 })
    const out = await saved()
    expect(out.tblW).toBe('<w:tblW w:w="6000" w:type="pct"/>')
    expect(out.grid.reduce((a, b) => a + b)).toBeCloseTo(SECTION * 15 * 1.2, -1)
  })

  it('a column resized afterwards moves the width with it', async () => {
    await open(table(DXA, FIXED))
    setWidth(percent(50))
    setSelectedColumnWidth(200, SECTION)(editor.state, editor.view.dispatch)
    expect(read().width).toMatchObject({ on: true, inPct: false })
    const out = await saved()
    expect(out.tblW).toBe(`<w:tblW w:w="${out.grid[0]! + out.grid[1]!}" w:type="dxa"/>`)
  })

  it('rejecting a tracked table change puts the recorded width back', () => {
    const restored = (w: string) => tblPrRestoreAttrs(`<w:tblPr>${w}</w:tblPr>`).tblWidth
    expect(restored(DXA)).toEqual({ type: 'dxa', twips: 6000 })
    expect(restored(PCT)).toEqual({ type: 'pct', pct: 50 })
    expect(restored('<w:tblW w:w="50%" w:type="pct"/>')).toEqual({ type: 'pct', pct: 50 })
    expect(restored(AUTO)).toEqual({ type: 'auto' })
  })
})

describe('Table Properties dialog', () => {
  let root: Root
  let host: HTMLElement
  beforeEach(() => vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true))
  afterEach(() => {
    act(() => root.unmount())
    host.remove()
    vi.unstubAllGlobals()
  })
  const mount = async (xml: string) => {
    await open(xml)
    host = document.createElement('div')
    document.body.append(host)
    root = createRoot(host)
    act(() =>
      root.render(
        createElement(TablePropertiesDialog, {
          editor,
          sectionContentWidthPx: SECTION,
          onClose: () => {},
        }),
      ),
    )
  }
  const field = () =>
    host.querySelector<HTMLInputElement>('.table-properties-width input:not([type="checkbox"])')!
  const set = (el: HTMLInputElement | HTMLSelectElement, value: string) =>
    act(() => {
      Object.getOwnPropertyDescriptor(Object.getPrototypeOf(el), 'value')!.set!.call(el, value)
      el.dispatchEvent(
        new Event(el instanceof HTMLSelectElement ? 'change' : 'input', { bubbles: true }),
      )
    })
  const measureIn = (unit: string) =>
    set(host.querySelector<HTMLSelectElement>('.table-properties-width select')!, unit)
  const autoFit = (at: number) =>
    act(() => host.querySelectorAll<HTMLInputElement>('input[name="table-autofit"]')[at]!.click())
  const ok = () =>
    act(() => host.querySelector<HTMLButtonElement>('.modal-actions .primary')!.click())

  it('AutoFit Fixed after AutoFit Window shows the width it saves, not the one given up', async () => {
    await mount(table(DXA, FIXED))
    const drawn = field().value
    set(field(), '3"')
    autoFit(1)
    expect(field().value).toBe('100')
    autoFit(2)
    expect(field().value).toBe(drawn)
    ok()
    const out = await saved()
    expect(out).toMatchObject({ tblW: DXA, layout: FIXED })
    // Fixed writes whole-pixel columns: the total is what the field showed
    expect(out.grid.reduce((a, b) => a + b)).toBe(6000)
  })

  it('the widest table keeps its width in percent and back', async () => {
    await mount(table(DXA, FIXED))
    set(field(), '22"')
    measureIn('pct')
    expect(field().value).toBe('338.46')
    measureIn('len')
    ok()
    expect((await saved()).tblW).toBe('<w:tblW w:w="31680" w:type="dxa"/>')
    act(() => root.unmount())
    editor.destroy()
    host.remove()

    await mount(table(DXA, FIXED))
    set(field(), '22"')
    measureIn('pct')
    ok()
    const out = await saved()
    expect(out.tblW).toBe('<w:tblW w:w="16923" w:type="pct"/>')
    expect(Math.abs(out.grid.reduce((a, b) => a + b) - 31680)).toBeLessThanOrEqual(2)
  })

  it('the panel keeps the height of the tallest tab seen', async () => {
    const heights: Record<string, number> = { Table: 500, Row: 200, Column: 120 }
    let open = 'Table'
    const spy = vi.spyOn(HTMLElement.prototype, 'offsetHeight', 'get')
    spy.mockImplementation(() => heights[open]!)
    await mount(table(DXA, FIXED))
    const panel = () => host.querySelector<HTMLElement>('.dlg-panel')!
    expect(panel().style.minHeight).toBe('')
    for (const [at, name] of [
      [1, 'Row'],
      [2, 'Column'],
    ] as const) {
      act(() => host.querySelectorAll<HTMLButtonElement>('[role="tab"]')[at]!.click())
      open = name
      expect(panel().style.minHeight).toBe('500px')
    }
    spy.mockRestore()
  })

  it.each([
    ['Table', 0, '.table-default-options'],
    ['Cell', 3, '.table-cell-options'],
  ])('Tab stays in the %s Options sheet', async (_, tab, selector) => {
    await mount(table(DXA, FIXED))
    act(() => host.querySelectorAll<HTMLButtonElement>('[role="tab"]')[tab]!.click())
    act(() =>
      [...host.querySelectorAll<HTMLButtonElement>('.table-properties-nav button')].at(-1)!.click(),
    )
    const sheet = host.querySelector<HTMLElement>(selector)!
    const last = [...sheet.querySelectorAll('button')].at(-1)!
    const press = (shiftKey: boolean) =>
      act(() => {
        document.activeElement!.dispatchEvent(
          new KeyboardEvent('keydown', { key: 'Tab', shiftKey, bubbles: true, cancelable: true }),
        )
      })
    last.focus()
    press(false)
    expect(sheet.contains(document.activeElement)).toBe(true)
    expect(document.activeElement).not.toBe(last)
    press(true)
    expect(document.activeElement).toBe(last)
  })
})
