// @vitest-environment jsdom
import { LANGS } from '@genoffice/i18n'
import { act, createElement, useState } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest'

import { t } from '../src/renderer/i18n/locale'
import { strings } from '../src/renderer/i18n/strings'
import { SortWarningDialog } from '../src/renderer/SortWarningDialog'

let root: Root | null = null

beforeAll(() => {
  ;(globalThis as Record<string, unknown>).IS_REACT_ACT_ENVIRONMENT = true
})

afterEach(async () => {
  await act(async () => root?.unmount())
  root = null
  document.body.innerHTML = ''
})

async function mount(element: React.ReactElement): Promise<void> {
  root = createRoot(document.body.appendChild(document.createElement('div')))
  await act(async () => root!.render(element))
}

const card = (): HTMLElement | null => document.querySelector('.sort-warning-dialog')
const radios = (): HTMLInputElement[] => [
  ...document.querySelectorAll<HTMLInputElement>('.sort-warning-dialog input[type="radio"]'),
]
const button = (kind: 'ok' | 'cancel'): HTMLButtonElement =>
  document.querySelector(
    kind === 'ok' ? '.modal-actions .primary' : '.modal-actions button:not(.primary)',
  )!
const click = (element: HTMLElement): Promise<void> => act(async () => element.click())
const press = (target: Element, key: string): Promise<void> =>
  act(async () => {
    target.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true }))
  })

async function open() {
  const onAnswer = vi.fn<(expand: boolean) => void>()
  const onClose = vi.fn()
  await mount(createElement(SortWarningDialog, { onAnswer, onClose }))
  return { onAnswer, onClose }
}

describe('Sort Warning', () => {
  it('says what a sort of the selection alone does, and opens on "expand"', async () => {
    await open()
    const dialog = card()!
    expect(dialog.getAttribute('role')).toBe('dialog')
    expect(dialog.getAttribute('aria-label')).toBe(t('dlgSortWarningTitle'))
    expect(dialog.querySelector('h2')!.textContent).toBe(t('dlgSortWarningTitle'))
    expect(dialog.querySelector('.dlg-message')!.textContent).toBe(t('dlgSortWarningText'))
    const [expand, keep] = radios()
    expect(radios()).toHaveLength(2)
    expect(expand!.closest('label')!.textContent).toBe(t('dlgSortWarningExpand'))
    expect(keep!.closest('label')!.textContent).toBe(t('dlgSortWarningKeep'))
    expect(expand!.checked).toBe(true)
    expect(keep!.checked).toBe(false)
    expect(document.activeElement).toBe(expand)
  })

  it('OK without a choice expands', async () => {
    const { onAnswer, onClose } = await open()
    await click(button('ok'))
    expect(onAnswer.mock.calls).toEqual([[true]])
    expect(onClose).toHaveBeenCalledOnce()
  })

  it('Enter on the choice answers like OK', async () => {
    const { onAnswer } = await open()
    await press(radios()[0]!, 'Enter')
    expect(onAnswer.mock.calls).toEqual([[true]])
  })

  it('the current selection can still be chosen', async () => {
    const { onAnswer } = await open()
    await click(radios()[1]!)
    expect(radios().map((radio) => radio.checked)).toEqual([false, true])
    await click(button('ok'))
    expect(onAnswer.mock.calls).toEqual([[false]])
  })

  it('Cancel and Escape answer nothing', async () => {
    const { onAnswer, onClose } = await open()
    await click(button('cancel'))
    expect(onClose).toHaveBeenCalledTimes(1)
    await press(radios()[0]!, 'Escape')
    expect(onClose).toHaveBeenCalledTimes(2)
    // Enter on Cancel is Cancel's own
    await press(button('cancel'), 'Enter')
    expect(onAnswer).not.toHaveBeenCalled()
  })

  it('is gone, and the focus back at its opener, before the answer is acted on', async () => {
    const opener = document.body.appendChild(document.createElement('button'))
    opener.focus()
    const seen: { open: boolean; focus: Element | null }[] = []
    function Host(): React.ReactElement | null {
      const [asking, setAsking] = useState(true)
      if (!asking) return null
      return createElement(SortWarningDialog, {
        onAnswer: () => seen.push({ open: card() !== null, focus: document.activeElement }),
        onClose: () => setAsking(false),
      })
    }
    await mount(createElement(Host))
    expect(card()!.contains(document.activeElement)).toBe(true)
    await click(button('ok'))
    expect(seen).toEqual([{ open: false, focus: opener }])
  })
})

describe('the words of the Sort Warning', () => {
  const KEYS = [
    'dlgSortWarningTitle',
    'dlgSortWarningText',
    'dlgSortWarningExpand',
    'dlgSortWarningKeep',
    'appSortedAscBy',
    'appSortedDescBy',
  ] as const

  it('are in every language, each in its own words', () => {
    expect(Object.keys(strings).sort()).toEqual([...LANGS].sort())
    for (const lang of LANGS) {
      for (const key of KEYS) {
        const text = strings[lang][key]
        expect(text, `${lang} ${key}`).toBeTruthy()
        if (lang !== 'en') expect(text, `${lang} ${key}`).not.toBe(strings.en[key])
      }
    }
  })

  it('say what lies next to the selection, and what sorting the selection alone does', () => {
    // The sentence stands above "expand", which is chosen first: it must not read as if the
    // data next to the selection were left out whatever is picked.
    expect(strings.en.dlgSortWarningText).toBe(
      'There is more data next to the selection. If only the selected part is sorted, the rows will no longer line up.',
    )
    // the same sentence in zh-CN, written as \u escapes
    expect(strings.zh.dlgSortWarningText).toBe(
      '\u6240\u9009\u533a\u57df\u65c1\u8fb9\u8fd8\u6709\u6570\u636e\u3002\u5982\u679c\u53ea\u6392\u9009\u4e2d\u7684\u90e8\u5206\uff0c\u5404\u884c\u5c06\u4e0d\u518d\u5bf9\u5e94\u3002',
    )
  })

  it('name the column in the messages of an expanded sort', () => {
    for (const lang of LANGS) {
      for (const key of ['appSortedAscBy', 'appSortedDescBy'] as const) {
        expect(strings[lang][key], `${lang} ${key}`).toContain('{col}')
      }
      expect(strings[lang].appSortedAscBy).not.toBe(strings[lang].appSortedDescBy)
    }
  })
})
