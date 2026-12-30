import { act, createElement } from 'react'
import { createRoot } from 'react-dom/client'
import { renderToStaticMarkup } from 'react-dom/server'
import { describe, expect, it } from 'vitest'
import type { LocalImageEdit } from '../src/renderer/ImageEditLayer'
import { OpacityMenu, currentTransparency } from '../src/renderer/OpacityMenu'
import { STROKE_WIDTHS } from '../src/renderer/draw-prefs'
import { REDACT_PATTERNS } from '../src/renderer/redact-patterns'
import { AiSplit } from '../src/renderer/ribbon/ai-split'
import type { PdfRibbonHost } from '../src/renderer/ribbon/host'
import { ARRANGE_GLYPHS } from '../src/renderer/ribbon/menu-glyphs'
import type { SharedGroups } from '../src/renderer/ribbon/shared-groups'
import { AnnotateTab } from '../src/renderer/ribbon/tab-annotate'
import { FormDesignTab } from '../src/renderer/ribbon/tab-form-design'
import { HomeTab } from '../src/renderer/ribbon/tab-home'

const noop = () => {}
const groups = {} as SharedGroups

/** only what the tabs read while rendering; `open` names the open menu's state */
const host = (open: Partial<PdfRibbonHost>) =>
  ({
    t: (key: string) => key,
    print: { printing: false, openPrintDlg: noop },
    exporting: null,
    redactions: [],
    digitalSignatures: [],
    drawColor: [0, 0, 0],
    drawWidth: 3,
    formFields: [],
    formWidgetEdits: new Map(),
    selectedFormFieldIds: ['a', 'b'],
    ...open,
  }) as unknown as PdfRibbonHost

const menuIn = (html: string) => {
  const root = document.createElement('div')
  root.innerHTML = html
  const menus = root.querySelectorAll('.rb-drop.layout-menu.rb-icon-menu')
  expect(menus).toHaveLength(1)
  return menus[0]!
}
const rows = (menu: Element) => [...menu.querySelectorAll('button')]
const expectGlyphs = (menu: Element) => {
  for (const button of rows(menu))
    expect(button.firstElementChild?.matches('svg.wd-icon'), button.textContent!).toBe(true)
}

describe('ribbon dropdown rows', () => {
  it('PDF Converter: every format has a glyph, in the same order', () => {
    const menu = menuIn(
      renderToStaticMarkup(createElement(HomeTab, { h: host({ convertOpen: true }), g: groups })),
    )
    expectGlyphs(menu)
    expect(rows(menu).map((b) => b.textContent)).toEqual([
      'convertToWord',
      'convertToExcel',
      'convertToPpt',
      'convertToMarkdown',
      'convertToHtml',
      'exportImages',
      'exportImagesJpg',
    ])
  })

  it('Find sensitive info: a menu of glyph rows', () => {
    const menu = menuIn(
      renderToStaticMarkup(
        createElement(AnnotateTab, { h: host({ redactFindOpen: true }), g: groups }),
      ),
    )
    expectGlyphs(menu)
    expect(menu.getAttribute('role')).toBe('menu')
    expect(menu.querySelectorAll('[role="menuitem"]')).toHaveLength(REDACT_PATTERNS.length + 1)
  })

  it('Thickness: the current width is the one checked row', () => {
    const menu = menuIn(
      renderToStaticMarkup(createElement(AnnotateTab, { h: host({ widthOpen: true }), g: groups })),
    )
    expect(rows(menu).map((b) => b.textContent)).toEqual(STROKE_WIDTHS.map((w) => `${w} pt`))
    const checked = menu.querySelectorAll('[role="menuitemradio"][aria-checked="true"]')
    expect([...checked].map((b) => b.textContent)).toEqual(['3 pt'])
    expect(checked[0]!.classList.contains('active')).toBe(true)
    expect(checked[0]!.querySelector('.rb-menu-check')).not.toBeNull()
  })

  it('Arrange: glyph rows keep their order and their own disabled condition', () => {
    const arrangeItems = Object.keys(ARRANGE_GLYPHS).map((how) => [
      how,
      how,
      how.startsWith('distribute') ? 3 : 2,
    ]) as PdfRibbonHost['arrangeItems']
    const menu = menuIn(
      renderToStaticMarkup(
        createElement(FormDesignTab, { h: host({ arrangeOpen: true, arrangeItems }) }),
      ),
    )
    expectGlyphs(menu)
    expect(rows(menu).map((b) => b.textContent)).toEqual(arrangeItems.map(([how]) => how))
    expect(
      rows(menu)
        .filter((b) => b.disabled)
        .map((b) => b.textContent),
    ).toEqual(['distributeH', 'distributeV'])
  })

  it('Genspark: the AI actions open in the same panel', () => {
    ;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true
    const el = document.createElement('div')
    const root = createRoot(el)
    const items = [{ label: 'Summarize', icon: createElement('svg'), run: noop }]
    act(() => root.render(createElement(AiSplit, { open: false, tip: '', onToggle: noop, items })))
    act(() => el.querySelector<HTMLButtonElement>('.rb-big-split-caret')!.click())
    const menu = menuIn(el.innerHTML)
    expect(menu.querySelector('[role="menuitem"] > .rb-menu-glyph > svg')).not.toBeNull()
    act(() => root.unmount())
  })
})

describe('image transparency', () => {
  const edit = (extra: Partial<LocalImageEdit>): LocalImageEdit => ({
    id: 'e',
    input: { kind: 'insertImage', pageIndex: 0, image: 'A', rect: [0, 0, 1, 1] } as never,
    ...extra,
  })

  it('reads the recorded level, 0 for untouched pixels', () => {
    expect(currentTransparency(undefined)).toBe(0)
    expect(currentTransparency(edit({}))).toBe(0)
    expect(currentTransparency(edit({ opacityBase: 'B', opacityPct: 50 }))).toBe(50)
    expect(currentTransparency(edit({ opacityBase: 'B' }))).toBeNull()
  })

  it('checks only the current preset', () => {
    const root = document.createElement('div')
    root.innerHTML = renderToStaticMarkup(
      createElement(OpacityMenu, { label: 'Transparency', current: 50, onPick: noop }),
    )
    expect(root.querySelectorAll('[role="menu"] > [role="menuitemradio"]')).toHaveLength(7)
    const checked = [...root.querySelectorAll('[aria-checked="true"]')]
    expect(checked.map((b) => b.textContent)).toEqual(['50%'])
    expect(checked[0]!.className).toBe('active')
  })
})
