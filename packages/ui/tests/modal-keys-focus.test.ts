/** @vitest-environment jsdom */
import { act, createElement as h } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { useModalKeys } from '../src/modal-keys'
import { pushEscapeLayer } from '../src/popover-dismiss'

const closed = vi.fn()
const pageKey = vi.fn()
const onPageKey = (e: KeyboardEvent) => pageKey(e.key)
let host: HTMLElement
let root: Root

function Dialog({ id }: { id: string }) {
  const keys = useModalKeys(() => closed(id), { restoreFocus: true })
  return h(
    'div',
    { id: `${id}-backdrop`, ref: keys.ref, onKeyDown: keys.onKeyDown },
    h(
      'div',
      { role: 'dialog', 'aria-modal': true },
      h('h2', null, id),
      h('input', { id: `${id}-first` }),
      h('button', { id: `${id}-last` }, 'OK'),
    ),
  )
}

beforeEach(() => {
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
  document.body.innerHTML = '<button id="page">page</button><div id="host"></div>'
  host = document.getElementById('host')!
  root = createRoot(host)
  window.addEventListener('keydown', onPageKey)
})

afterEach(() => {
  act(() => root.unmount())
  window.removeEventListener('keydown', onPageKey)
  vi.clearAllMocks()
  vi.unstubAllGlobals()
})

const show = (...ids: string[]) =>
  act(() => root.render(ids.map((id) => h(Dialog, { key: id, id }))))
const el = (id: string) => document.getElementById(id)!
const focused = () => document.activeElement!.id
const blur = () => act(() => (document.activeElement as HTMLElement).blur())

function press(key: string, init: KeyboardEventInit = {}): KeyboardEvent {
  const e = new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true, ...init })
  act(() => void document.activeElement!.dispatchEvent(e))
  return e
}

/** what the browser does on a press: the nearest focusable ancestor takes the focus, or none */
function pressBlank(target: Element): void {
  const to = target.closest<HTMLElement>('[tabindex], input, button')
  act(() => (to ? to.focus() : (document.activeElement as HTMLElement).blur()))
}

describe('useModalKeys after a press on a blank spot', () => {
  it('keeps the focus in the modal, without a ring, and Escape closes', () => {
    show('a')
    pressBlank(host.querySelector('h2')!)
    expect(focused()).toBe('a-backdrop')
    expect(el('a-backdrop').style.outlineStyle || el('a-backdrop').style.outline).toBe('none')
    press('Escape')
    expect(closed.mock.calls).toEqual([['a']])
    expect(pageKey).not.toHaveBeenCalled()
  })

  it('goes on with Tab at either end', () => {
    show('a')
    pressBlank(host.querySelector('h2')!)
    press('Tab')
    expect(focused()).toBe('a-first')
    pressBlank(host.querySelector('h2')!)
    press('Tab', { shiftKey: true })
    expect(focused()).toBe('a-last')
  })
})

describe('useModalKeys with the focus on the page', () => {
  it('closes on Escape and keeps the key from the page', () => {
    show('a')
    blur()
    expect(document.activeElement).toBe(document.body)
    expect(press('Escape').defaultPrevented).toBe(true)
    expect(closed.mock.calls).toEqual([['a']])
    expect(pageKey).not.toHaveBeenCalled()
  })

  it('takes Tab back in both directions', () => {
    show('a')
    blur()
    expect(press('Tab').defaultPrevented).toBe(true)
    expect(focused()).toBe('a-first')
    act(() => el('page').focus())
    press('Tab', { shiftKey: true })
    expect(focused()).toBe('a-last')
    expect(pageKey).not.toHaveBeenCalled()
  })

  it('leaves the keys alone once it is closed', () => {
    show('a')
    show()
    blur()
    expect(press('Tab').defaultPrevented).toBe(false)
    press('Escape')
    expect(closed).not.toHaveBeenCalled()
    expect(pageKey.mock.calls).toEqual([['Tab'], ['Escape']])
  })

  it('leaves Tab to a modal of the app that lies over it', () => {
    show('a')
    const over = document.createElement('div')
    over.setAttribute('aria-modal', 'true')
    over.innerHTML = '<button id="over">OK</button>'
    document.body.append(over)
    act(() => el('over').focus())
    expect(press('Tab').defaultPrevented).toBe(false)
    expect(focused()).toBe('over')
  })
})

it('opens on the first control that can take the focus', () => {
  const Upload = () => {
    const keys = useModalKeys(() => {})
    return h(
      'div',
      { ref: keys.ref, onKeyDown: keys.onKeyDown },
      h('input', { type: 'file', style: { display: 'none' } }),
      h('input', { style: { display: 'none' } }),
      h('button', { id: 'choose' }, 'Choose'),
      h('button', { id: 'ok' }, 'OK'),
    )
  }
  act(() => root.render(h(Upload)))
  expect(focused()).toBe('choose')
  press('Tab', { shiftKey: true })
  expect(focused()).toBe('ok')
  press('Tab')
  expect(focused()).toBe('choose')
})

describe('two modals', () => {
  it('only the top one answers, then the one under it', () => {
    show('a')
    show('a', 'b')
    expect(focused()).toBe('b-first')
    blur()
    press('Tab')
    expect(focused()).toBe('b-first')
    press('Tab', { shiftKey: true })
    expect(focused()).toBe('b-last')
    blur()
    press('Escape')
    expect(closed.mock.calls).toEqual([['b']])
    show('a')
    expect(focused()).toBe('a-first')
    press('Escape')
    expect(closed.mock.calls).toEqual([['b'], ['a']])
  })

  it('answers over a dialog that has its own stack on the window', () => {
    // as in Sheets: an Escape layer, and a listener that fetches Tab when the focus is elsewhere
    const lower = vi.fn()
    const pop = pushEscapeLayer(lower)
    const fetchTab = (e: KeyboardEvent) => e.key === 'Tab' && el('page').focus()
    window.addEventListener('keydown', fetchTab)
    show('a')
    press('Tab', { shiftKey: true })
    expect(focused()).toBe('a-last')
    blur()
    press('Tab')
    expect(focused()).toBe('a-first')
    press('Escape')
    expect(closed.mock.calls).toEqual([['a']])
    expect(lower).not.toHaveBeenCalled()
    window.removeEventListener('keydown', fetchTab)
    pop()
  })
})

it('an open list inside closes before the modal', () => {
  show('a')
  const list = vi.fn()
  const pop = pushEscapeLayer(list)
  press('Escape')
  expect(list).toHaveBeenCalledTimes(1)
  expect(closed).not.toHaveBeenCalled()
  pop()
})
