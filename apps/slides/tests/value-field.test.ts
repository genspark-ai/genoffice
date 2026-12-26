import { act, createElement, type ComponentProps } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { ValueField } from '../src/renderer/components/ValueField'

;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true

describe('ValueField', () => {
  let root: Root
  let host: HTMLElement
  const onCommit = vi.fn()
  beforeEach(() => {
    onCommit.mockReset()
    host = document.body.appendChild(document.createElement('div'))
    root = createRoot(host)
  })
  afterEach(() => {
    act(() => root.unmount())
    host.remove()
  })

  const show = (value: number, more: Partial<ComponentProps<typeof ValueField>> = {}) =>
    act(() =>
      root.render(
        createElement(ValueField, {
          value,
          format: (v: number) => `${v} pt`,
          parse: (raw: string) => (Number.isNaN(parseFloat(raw)) ? null : parseFloat(raw)),
          next: (from: number, dir: 1 | -1) => Math.min(9, from + dir),
          onCommit,
          ...more,
        }),
      ),
    )
  const input = () => host.querySelector('input')!
  const press = (key: string) => {
    const event = new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true })
    act(() => void input().dispatchEvent(event))
    return event
  }
  const type = (value: string) =>
    act(() => {
      input().focus()
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(
        input(),
        value,
      )
      input().dispatchEvent(new Event('input', { bubbles: true }))
    })
  const arrow = (step: 'up' | 'down') =>
    act(() => host.querySelector<HTMLElement>(`[data-step=${step}]`)!.click())

  it('takes what is typed on Enter, and keeps that key from the slide', () => {
    show(3)
    type('5')
    const enter = press('Enter')
    expect(enter.defaultPrevented).toBe(true)
    expect(onCommit.mock.calls).toEqual([[5]])
    // the model has not answered yet
    expect(input().value).toBe('3 pt')
    show(5)
    expect(input().value).toBe('5 pt')
  })

  it('only being looked at, or typed over with nonsense, it sends nothing', () => {
    show(3)
    act(() => input().focus())
    act(() => input().blur())
    type('abc')
    press('Enter')
    expect(onCommit).not.toHaveBeenCalled()
    expect(input().value).toBe('3 pt')
  })

  it('quick steps add up before the model has answered', () => {
    show(3)
    arrow('up')
    press('ArrowUp')
    press('ArrowUp')
    expect(onCommit.mock.calls).toEqual([[4], [5], [6]])
    expect(document.activeElement).toBe(input())
  })

  it('steps from what is typed, and sends nothing at the end of the range', () => {
    show(3)
    type('8')
    arrow('up')
    show(9)
    arrow('up')
    expect(onCommit.mock.calls).toEqual([[9]])
  })

  it('the arrow keys can go by another step', () => {
    show(3, { keyNext: (from, dir) => from + dir / 2 })
    press('ArrowDown')
    expect(onCommit.mock.calls).toEqual([[2.5]])
  })

  it('a refused keystroke is not let in', () => {
    show(3, { refuse: (raw) => parseFloat(raw) > 9 })
    type('9')
    type('99')
    expect(input().value).toBe('9')
  })

  it('undo is the deck’s until something is typed', () => {
    show(3)
    const ready = () => input().getAttribute('data-deck-undo-ready')
    expect(ready()).toBe('true')
    type('4')
    expect(ready()).toBeNull()
    press('Enter')
    expect(ready()).toBe('true')
  })
})
