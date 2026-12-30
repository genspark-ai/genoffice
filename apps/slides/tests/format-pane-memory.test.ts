// @vitest-environment jsdom
import { act, createElement } from 'react'
import { createRoot } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'

import { PaneResizer, usePaneWidth } from '@genoffice/ui'

import { PANE_WIDTH_KEY, useKept } from '../src/renderer/format-pane-memory'

;(globalThis as Record<string, unknown>).IS_REACT_ACT_ENVIRONMENT = true

function mount(component: () => React.ReactNode): { host: HTMLElement; unmount: () => void } {
  const host = document.createElement('div')
  document.body.append(host)
  const root = createRoot(host)
  act(() => root.render(createElement(component)))
  return {
    host,
    unmount: () => {
      act(() => root.unmount())
      host.remove()
    },
  }
}

describe('format pane memory', () => {
  it('reopens on the tab and with the sections it was left with', () => {
    let pick: () => void = () => {}
    const Pane = () => {
      const [tab, setTab] = useKept('shapeSub')
      const [shadow, setShadow] = useKept('shadow')
      pick = () => {
        setTab('size')
        setShadow((open) => !open)
      }
      return `${tab}:${shadow}`
    }
    const first = mount(Pane)
    expect(first.host.textContent).toBe('fill:false')
    act(() => pick())
    expect(first.host.textContent).toBe('size:true')
    first.unmount()
    const again = mount(Pane)
    expect(again.host.textContent).toBe('size:true')
    again.unmount()
  })
})

describe('format pane width', () => {
  const Pane = () => {
    const [width, setWidth] = usePaneWidth(PANE_WIDTH_KEY)
    return createElement(
      'div',
      { style: { width } },
      createElement(PaneResizer, { width, onWidth: setWidth }),
    )
  }
  const widthOf = (host: HTMLElement) => (host.firstElementChild as HTMLElement).style.width
  const pointer = (type: string, clientX: number) =>
    new MouseEvent(type, { clientX, button: 0, bubbles: true, cancelable: true })
  const drag = (host: HTMLElement, by: number) =>
    act(() => {
      host.querySelector('.gs-pane-resizer')!.dispatchEvent(pointer('pointerdown', 700))
      window.dispatchEvent(pointer('pointermove', 700 + by))
      window.dispatchEvent(pointer('pointerup', 700 + by))
    })

  beforeEach(() => {
    localStorage.clear()
    window.innerWidth = 1400
  })
  afterEach(() => localStorage.clear())

  it('follows the dragged edge and is remembered', () => {
    const first = mount(Pane)
    expect(widthOf(first.host)).toBe('296px')
    drag(first.host, -84)
    expect(widthOf(first.host)).toBe('380px')
    act(() => void window.dispatchEvent(pointer('pointermove', 100)))
    expect(widthOf(first.host)).toBe('380px')
    first.unmount()
    const again = mount(Pane)
    expect(widthOf(again.host)).toBe('380px')
    again.unmount()
  })

  it('stays between its limits, and gives way in a narrow window without forgetting', () => {
    const { host, unmount } = mount(Pane)
    drag(host, 400)
    expect(widthOf(host)).toBe('280px')
    drag(host, -900)
    expect(widthOf(host)).toBe('520px')
    act(() => {
      window.innerWidth = 700
      window.dispatchEvent(new Event('resize'))
    })
    expect(widthOf(host)).toBe('350px')
    act(() => {
      window.innerWidth = 1400
      window.dispatchEvent(new Event('resize'))
    })
    expect(widthOf(host)).toBe('520px')
    unmount()
  })
})
