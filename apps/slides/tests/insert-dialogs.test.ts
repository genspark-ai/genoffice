import { afterEach, describe, expect, it, vi } from 'vitest'

// drawing a slide needs a canvas
vi.mock('../src/renderer/SlideThumb', () => ({ SlideThumb: () => null }))

import { act, createElement, type ReactElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { ActionSettingsDialog } from '../src/renderer/components/ActionSettingsDialog'
import {
  HeaderFooterDialog,
  LinkDialog,
  TableInsertDialog,
} from '../src/renderer/components/InsertDialogs'
import { InsertObjectDialog } from '../src/renderer/components/InsertObjectDialog'
import { t } from '../src/renderer/i18n/locale'

;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true

const roots: Array<{ root: Root; container: HTMLElement }> = []
afterEach(() => {
  for (const { root, container } of roots.splice(0)) {
    act(() => root.unmount())
    container.remove()
  }
})

async function mount(element: ReactElement) {
  const container = document.createElement('div')
  document.body.appendChild(container)
  const root = createRoot(container)
  await act(async () => root.render(element))
  roots.push({ root, container })
  return container
}

const click = (el: Element) => act(() => (el as HTMLElement).click())
const byText = (root: Element, selector: string, text: string) =>
  [...root.querySelectorAll(selector)].find((el) => el.textContent === text)!
const box = (root: Element, text: string) =>
  byText(root, 'label', text).querySelector('input') as HTMLInputElement
const field = (root: Element, name: string) =>
  root.querySelector(`input[aria-label="${name}"]`) as HTMLInputElement
const press = (el: Element, key: string) =>
  act(() => {
    el.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true }))
  })
const type = (el: HTMLInputElement, value: string) =>
  act(() => {
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(el, value)
    el.dispatchEvent(new Event('input', { bubbles: true }))
  })

describe('Header and Footer', () => {
  const off = { footer: null, slideNum: false, date: null }

  it('shows the fields of a box that is off, disabled, and marks what is on in the preview', async () => {
    const onApply = vi.fn()
    const c = await mount(
      createElement(HeaderFooterDialog, {
        initial: off,
        onApply,
        onApplyPages: vi.fn(),
        onClose: vi.fn(),
      }),
    )
    expect(c.querySelector('[role="tab"]')).toBeNull()
    const footer = field(c, t('ribbonDlgFooter'))
    expect(footer.disabled).toBe(true)
    expect(box(c, t('ribbonDlgAutoUpdate')).disabled).toBe(true)
    expect(c.querySelectorAll('.hf-box.on')).toHaveLength(0)

    click(box(c, t('ribbonDlgFooter')))
    expect(document.activeElement).toBe(footer)
    type(footer, ' Confidential ')
    click(box(c, t('ribbonDlgDateTime')))
    const fixed = field(c, t('ribbonDlgDateFixed'))
    expect(fixed.disabled).toBe(true)
    click(box(c, t('ribbonDlgDateFixed')))
    expect(fixed.disabled).toBe(false)
    type(fixed, '1 May')
    expect(c.querySelectorAll('.hf-box.on')).toHaveLength(2)
    press(footer, 'Enter')
    expect(onApply).toHaveBeenCalledWith({
      footer: 'Confidential',
      slideNum: false,
      date: '1 May',
      dateAuto: false,
    })
  })

  it('applies the tab that is open', async () => {
    const onApply = vi.fn()
    const onApplyPages = vi.fn()
    const c = await mount(
      createElement(HeaderFooterDialog, {
        initial: { ...off, pages: { header: 'Draft', footer: null, date: null, pageNumber: true } },
        onApply,
        onApplyPages,
        onClose: vi.fn(),
      }),
    )
    click(byText(c, '[role="tab"]', t('ribbonDlgHfTabNotes')))
    click(c.querySelector('.primary')!)
    expect(onApply).not.toHaveBeenCalled()
    expect(onApplyPages).toHaveBeenCalledWith({
      header: 'Draft',
      footer: null,
      date: null,
      pageNumber: true,
    })
  })
})

it('Insert Table: the arrows step the counts and Enter inserts', async () => {
  const onInsert = vi.fn()
  const c = await mount(createElement(TableInsertDialog, { onInsert, onClose: vi.fn() }))
  const [cols] = c.querySelectorAll('input')
  expect(document.activeElement).toBe(cols)
  click(c.querySelector('[data-step="up"]')!)
  expect(cols!.value).toBe('6')
  press(cols!, 'Enter')
  expect(onInsert).toHaveBeenCalledWith(2, 6)
})

it('Hyperlink: each tab gives its own kind of link, Remove Link clears it', async () => {
  const onApply = vi.fn()
  const c = await mount(
    createElement(LinkDialog, {
      initial: { kind: 'url', url: 'https://a.example' },
      slideCount: 3,
      currentSlide: 0,
      onApply,
      onClose: vi.fn(),
    }),
  )
  press(c.querySelector('.dlg-body input')!, 'Enter')
  expect(onApply).toHaveBeenLastCalledWith({ kind: 'url', url: 'https://a.example' })
  click(byText(c, '[role="tab"]', t('ribbonDlgPlaceInDoc')))
  click(c.querySelector('.primary')!)
  expect(onApply).toHaveBeenLastCalledWith({ kind: 'slide', slideIndex: 1 })
  click(byText(c, 'button', t('ribbonRemoveLink')))
  expect(onApply).toHaveBeenLastCalledWith(null)
})

describe('Action Settings', () => {
  it('the custom show list opens on the linked show, and the arrows and Enter pick another', async () => {
    const onApply = vi.fn()
    const c = await mount(
      createElement(ActionSettingsDialog, {
        initial: { click: { link: { kind: 'customshow', id: 2 } } },
        slideCount: 3,
        currentSlide: 0,
        customShows: [1, 2, 3].map((n) => ({ id: `${n}`, name: `Show ${n}`, slideIndices: [0] })),
        onApply,
        onClose: vi.fn(),
      }),
    )
    click(c.querySelector('.gs-dd-btn')!)
    click(byText(c, '[role="option"]', t('ribbonActionCustomShow')))
    const picked = document.activeElement!
    expect(picked.textContent).toBe('Show 2')
    press(picked, 'ArrowDown')
    expect(document.activeElement!.textContent).toBe('Show 3')
    press(document.activeElement!, 'Enter')
    expect(c.querySelector('.action-show-name')!.textContent).toBe('Show 3')
    click(c.querySelector('.action-settings-dlg .primary')!)
    expect(onApply).toHaveBeenCalledWith({ click: { link: { kind: 'customshow', id: 3 } } })
  })

  it('the sound list drops the sound, as clearing its box does', async () => {
    const onApply = vi.fn()
    const c = await mount(
      createElement(ActionSettingsDialog, {
        initial: { click: { link: null, sound: { name: 'ding.wav', rId: 'rId2' } } },
        slideCount: 1,
        currentSlide: 0,
        customShows: [],
        onApply,
        onClose: vi.fn(),
      }),
    )
    click(c.querySelectorAll('.gs-dd-btn')[1]!)
    click(byText(c, '[role="option"]', t('ribbonTransSoundNone')))
    expect(box(c, t('ribbonActionPlaySound').replace(/[:：]$/, '')).checked).toBe(false)
    click(c.querySelector('.primary')!)
    expect(onApply).toHaveBeenCalledWith({ click: null })
  })
})

it('Insert Object: makes the picked kind, as an icon when ticked', async () => {
  const onCreate = vi.fn()
  const c = await mount(
    createElement(InsertObjectDialog, { onCreate, onFromFile: vi.fn(), onClose: vi.fn() }),
  )
  click(c.querySelectorAll('[role="option"]')[2]!)
  click(box(c, t('ribbonObjectDisplayAsIcon')))
  click(c.querySelector('.primary')!)
  expect(onCreate).toHaveBeenCalledWith(expect.objectContaining({ ext: 'docx' }), true)
})
