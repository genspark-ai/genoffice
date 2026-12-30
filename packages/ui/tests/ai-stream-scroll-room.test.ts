/** @vitest-environment jsdom */
import { act, createElement, useRef } from 'react'
import { createRoot } from 'react-dom/client'
import { afterEach, expect, it, vi } from 'vitest'
import { useAiStreamScroll } from '../src/ai-stream-scroll'

afterEach(() => vi.unstubAllGlobals())

const PAD = 32
const TURN = 100

function Chat({ sent }: { sent: boolean }) {
  const ref = useRef<HTMLDivElement>(null)
  const follow = useRef(true)
  const onScroll = useAiStreamScroll(ref, follow, [sent])
  return createElement(
    'div',
    { ref, onScroll, className: 'chat', style: { paddingTop: PAD } },
    sent && createElement('div', { className: 'ai-msg-user' }, 'Make a site'),
  )
}

it('gives the room back when a taller composer takes the space', () => {
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
  let resized = (): void => {}
  vi.stubGlobal(
    'ResizeObserver',
    class {
      constructor(cb: () => void) {
        resized = cb
      }
      observe(): void {}
      disconnect(): void {}
    },
  )
  // jsdom has no layout: a flex scroller gets the free space, but never less than its padding
  let free = 660
  const host = document.createElement('div')
  document.body.append(host)
  const root = createRoot(host)
  act(() => root.render(createElement(Chat, { sent: false })))
  const el = host.querySelector<HTMLElement>('.chat')!
  const padBottom = (): number => parseFloat(el.style.paddingBottom) || 0
  Object.defineProperty(el, 'clientHeight', { get: () => Math.max(free, PAD + padBottom()) })
  const rect = vi.spyOn(HTMLElement.prototype, 'getBoundingClientRect')
  rect.mockImplementation(function (this: HTMLElement) {
    return (this === el ? new DOMRect(0, 0, 300, free) : new DOMRect(0, PAD, 300, TURN)) as DOMRect
  })

  act(() => root.render(createElement(Chat, { sent: true })))
  expect(padBottom()).toBe(660 - PAD - TURN)

  free = 300
  el.scrollTop = 7
  resized()
  expect(padBottom()).toBe(300 - PAD - TURN)
  expect(el.clientHeight).toBe(300)
  expect(el.scrollTop).toBe(7)

  act(() => root.unmount())
  host.remove()
  rect.mockRestore()
})
