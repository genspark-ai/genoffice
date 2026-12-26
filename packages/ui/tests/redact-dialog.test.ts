/**
 * @vitest-environment jsdom
 */
import { afterEach, describe, expect, it, vi } from 'vitest'
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { sanitizeLabel } from '@genoffice/agent-core/redact-core'
import { LANGS, type Lang } from '@genoffice/i18n'
import { RedactDialog, type RedactDialogProps } from '../src/RedactDialog'
import { REDACT_LABELS } from '../src/strings-redact'

;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true

const SECRET = '13800138000'
let host: HTMLDivElement
let root: Root
afterEach(() => {
  act(() => root.unmount())
  host.remove()
})

function open(props: Partial<RedactDialogProps> = {}, lang: Lang = 'en') {
  host = document.createElement('div')
  document.body.append(host)
  root = createRoot(host)
  const onSubmit = vi.fn()
  const onCancel = vi.fn()
  act(() =>
    root.render(
      createElement(RedactDialog, {
        selection: SECRET,
        usedLabels: [],
        onSubmit,
        onCancel,
        lang,
        t: (key) => key,
        ...props,
      }),
    ),
  )
  return { input: host.querySelector('input')!, onSubmit, onCancel }
}

describe('the dialog that names hidden content', () => {
  it('offers a name made without the selection, fully selected', () => {
    const { input, onSubmit } = open()
    expect(input.value).toBe('Hidden content 1')
    expect([input.selectionStart, input.selectionEnd]).toEqual([0, input.value.length])
    act(() => host.querySelector<HTMLButtonElement>('.btn-primary')!.click())
    expect(onSubmit).toHaveBeenCalledWith('Hidden content 1')
  })

  it('goes on after the names in the file, in whichever language they were given', () => {
    expect(open({ usedLabels: ['\u9690\u85cf\u5185\u5bb9 2', 'client phone'] }).input.value).toBe(
      'Hidden content 3',
    )
  })

  it('opens with the stored name of content that is hidden already', () => {
    expect(open({ storedLabel: 'client phone', usedLabels: ['client phone'] }).input.value).toBe(
      'client phone',
    )
  })

  it('keeps the offered name while it is open', () => {
    const { input } = open()
    act(() =>
      root.render(
        createElement(RedactDialog, {
          selection: SECRET,
          usedLabels: ['Hidden content 1'],
          onSubmit: () => {},
          onCancel: () => {},
          lang: 'en',
          t: (key) => key,
        }),
      ),
    )
    expect(input.value).toBe('Hidden content 1')
  })

  it('shows the selection and says who sees it', () => {
    open()
    expect(host.querySelector('.redact-dialog-selection')!.textContent).toBe(SECRET)
    expect(host.querySelector('.dlg-grid .redact-dialog-note')!.textContent).toBe(
      'Only you see this; AI does not.',
    )
  })

  it('has no selection row when there is nothing to show', () => {
    open({ selection: '' })
    expect(host.querySelector('.redact-dialog-selection')).toBeNull()
    expect(host.querySelector('.dlg-grid .redact-dialog-note')).toBeNull()
  })

  it('cancels once on Escape', () => {
    const { input, onCancel } = open()
    act(() => {
      input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }))
    })
    expect(onCancel).toHaveBeenCalledTimes(1)
  })

  it('submits on Enter, but not on the one that confirms an IME candidate', () => {
    const { input, onSubmit } = open()
    const enter = (init: KeyboardEventInit = {}) =>
      act(() => {
        input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, ...init }))
      })
    enter({ isComposing: true })
    act(() => void input.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true })))
    enter()
    act(() => void input.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true })))
    enter()
    expect(onSubmit).not.toHaveBeenCalled()
    act(() => root.unmount())
    host.remove()
    const next = open()
    act(() => {
      next.input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }))
    })
    expect(next.onSubmit).toHaveBeenCalledWith('Hidden content 1')
  })

  it('has a default name of its own in every language, which the marker can carry', () => {
    const names = LANGS.map((lang) => REDACT_LABELS[lang].defaultName)
    expect(new Set(names).size).toBe(LANGS.length)
    for (const name of names) {
      expect(sanitizeLabel(`${name} 1000`, { forComment: true })).toBe(`${name} 1000`)
    }
  })
})
