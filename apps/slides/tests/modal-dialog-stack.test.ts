import { act, createElement, useState } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { useModalDialog } from '../src/renderer/components/modal-dialog'

;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true

const h = createElement
let container: HTMLElement
let root: Root
const slideTab = vi.fn()
const onSlideKey = (e: KeyboardEvent) => e.key === 'Tab' && slideTab()

function Upper({ onClose }: { onClose: () => void }) {
  const { titleId, dialogProps } = useModalDialog(onClose)
  const radio = (id: string, checked = false) =>
    h('input', { id, type: 'radio', name: 'scope', defaultChecked: checked })
  return h('div', dialogProps, [
    h('h2', { key: 't', id: titleId }, 'Upper'),
    h('span', { key: 'r' }, radio('one'), radio('two', true)),
    h('button', { key: 'ok', id: 'upper-ok' }, 'OK'),
  ])
}

/** `nested` puts the upper dialog inside the card of the lower one */
function Lower({ nested }: { nested: boolean }) {
  const { titleId, dialogProps } = useModalDialog(() => onLowerClose())
  const [open, setOpen] = useState(false)
  const upper = open && h(Upper, { key: 'u', onClose: () => setOpen(false) })
  return h('div', null, [
    h('div', { key: 'c', ...dialogProps }, [
      h('h2', { key: 't', id: titleId }, 'Lower'),
      h('button', { key: 'a', id: 'opener', onClick: () => setOpen(true) }, 'More\u2026'),
      h('button', { key: 'b', id: 'lower-ok' }, 'OK'),
      nested && upper,
    ]),
    !nested && upper,
  ])
}
const onLowerClose = vi.fn()

const el = (id: string) => document.getElementById(id)!
const press = (key: string, shiftKey = false) =>
  act(() => {
    document.activeElement!.dispatchEvent(
      new KeyboardEvent('keydown', { key, shiftKey, bubbles: true, cancelable: true }),
    )
  })

beforeEach(() => {
  window.addEventListener('keydown', onSlideKey)
  container = document.createElement('div')
  document.body.appendChild(container)
  root = createRoot(container)
})
afterEach(() => {
  act(() => root.unmount())
  container.remove()
  window.removeEventListener('keydown', onSlideKey)
  vi.clearAllMocks()
})

describe.each([
  ['beside the lower card', false],
  ['inside the lower card', true],
])('a dialog over another one, %s', (_where, nested) => {
  const open = () => {
    act(() => root.render(h(Lower, { nested })))
    act(() => el('opener').click())
  }

  it('keeps Tab to itself in both directions, a radio group being one stop', () => {
    open()
    expect(document.activeElement).toBe(el('two'))
    press('Tab', true)
    expect(document.activeElement).toBe(el('upper-ok'))
    press('Tab')
    expect(document.activeElement).toBe(el('two'))
  })

  it('takes a lost focus back, and the slide does not see the key', () => {
    open()
    for (const [back, id] of [
      [false, 'two'],
      [true, 'upper-ok'],
    ] as const) {
      ;(document.activeElement as HTMLElement).blur()
      press('Tab', back)
      expect(document.activeElement).toBe(el(id))
    }
    expect(slideTab).not.toHaveBeenCalled()
  })

  it('closes alone on Escape, and the lower dialog has its Tab and Escape again', () => {
    open()
    press('Escape')
    expect(document.getElementById('upper-ok')).toBeNull()
    expect(onLowerClose).not.toHaveBeenCalled()
    expect(document.activeElement).toBe(el('opener'))
    press('Tab', true)
    expect(document.activeElement).toBe(el('lower-ok'))
    press('Escape')
    expect(onLowerClose).toHaveBeenCalledTimes(1)
  })
})

it('the dialog opened last lies over one that comes later in the page', () => {
  function Card({ id }: { id: string }) {
    const { titleId, dialogProps } = useModalDialog(() => {})
    const card = h('div', dialogProps, h('h2', { id: titleId }, id), h('button', null, 'OK'))
    return h('div', { className: 'modal-backdrop', id, style: { zIndex: 100 } }, card)
  }
  const render = (first: boolean) =>
    act(() =>
      root.render([first && h(Card, { key: 'a', id: 'a' }), h(Card, { key: 'b', id: 'b' })]),
    )
  render(false)
  render(true)
  expect(Number(el('a').style.zIndex)).toBeGreaterThan(Number(el('b').style.zIndex))
})

it('without a dialog Tab is left alone', () => {
  press('Tab')
  expect(slideTab).toHaveBeenCalledTimes(1)
})
