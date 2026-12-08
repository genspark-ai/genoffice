/** In crop mode the picture is dragged under the frame, with no limit, and a press on it does not end the crop. */
import { afterEach, describe, expect, it, vi } from 'vitest'
import { createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { flushSync } from 'react-dom'
import { CropOverlay } from '../src/renderer/CropOverlay'

const box = { x: 100, y: 50, w: 200, h: 100 }
let mounted: { root: Root; container: HTMLElement } | null = null
afterEach(() => {
  mounted?.root.unmount()
  mounted?.container.remove()
  mounted = null
})

function mount(onConfirm: (...args: unknown[]) => void): HTMLElement {
  const container = document.createElement('div')
  document.body.appendChild(container)
  const root = createRoot(container)
  mounted = { root, container }
  flushSync(() =>
    root.render(createElement(CropOverlay, { box, fullBox: box, onConfirm, onCancel: vi.fn() })),
  )
  return container
}
const mouse = (target: EventTarget, type: string, x: number, y: number): void =>
  flushSync(() => {
    target.dispatchEvent(
      new MouseEvent(type, { bubbles: true, cancelable: true, button: 0, clientX: x, clientY: y }),
    )
  })
const enter = (): void =>
  flushSync(() => {
    window.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', cancelable: true }))
  })

describe('dragging the picture while cropping', () => {
  it('moves the picture under a frame that stays, as far as wholly out of it', () => {
    const onConfirm = vi.fn()
    const at = mount(onConfirm)
    const pan = at.querySelector('.crop-pan') as HTMLElement
    for (let i = 1; i <= 3; i++) {
      mouse(pan, 'mousedown', 150, 80)
      mouse(window, 'mousemove', 550, 80)
      mouse(window, 'mouseup', 550, 80)
    }
    expect(onConfirm).not.toHaveBeenCalled()
    expect((at.querySelector('.crop-frame') as HTMLElement).style.left).toBe('100px')
    expect(pan.style.left).toBe('1300px')
    enter()
    const [rect, frame] = onConfirm.mock.calls[0] as [Record<string, number>, typeof box]
    expect(rect.l).toBeCloseTo(-6, 9)
    expect(rect.r).toBeCloseTo(6, 9)
    expect(rect.t).toBe(0)
    expect(rect.b).toBe(0)
    expect(frame).toEqual(box)
  })

  it('a handle dragged outward takes the frame past the edge of the picture', () => {
    const onConfirm = vi.fn()
    const at = mount(onConfirm)
    const handles = [...at.querySelectorAll('.crop-handle')] as HTMLElement[]
    const east = handles.find((h) => h.style.left === '296px' && h.style.top === '96px')!
    mouse(east, 'mousedown', 300, 100)
    mouse(window, 'mousemove', 350, 100)
    mouse(window, 'mouseup', 350, 100)
    enter()
    const [rect, frame] = onConfirm.mock.calls[0] as [Record<string, number>, typeof box]
    expect(rect).toEqual({ l: 0, t: 0, r: -0.25, b: 0 })
    expect(frame).toEqual({ x: 100, y: 50, w: 250, h: 100 })
  })
})
