/** @vitest-environment jsdom */
import { afterEach, beforeEach, expect, it, vi } from 'vitest'
import { installScreenTips } from '../src/screentip'

let uninstall: () => void
let button: HTMLButtonElement

function rect(left: number, top: number, width: number, height: number): DOMRect {
  return {
    left,
    top,
    width,
    height,
    right: left + width,
    bottom: top + height,
    x: left,
    y: top,
    toJSON: () => ({}),
  } as DOMRect
}

function tipEl(): HTMLElement {
  return document.getElementById('ui-screentip') as HTMLElement
}

function hoverAt(el: Element, x: number, y: number): void {
  el.dispatchEvent(new MouseEvent('pointerover', { bubbles: true, clientX: x, clientY: y }))
  el.dispatchEvent(new MouseEvent('pointermove', { bubbles: true, clientX: x, clientY: y }))
}

beforeEach(() => {
  vi.useFakeTimers()
  Object.defineProperty(window, 'innerWidth', { configurable: true, value: 1200 })
  Object.defineProperty(window, 'innerHeight', { configurable: true, value: 800 })
  // a 24px toolbar icon near the top of the window
  button = document.createElement('button')
  button.setAttribute('data-tip', 'Bold')
  button.getBoundingClientRect = () => rect(100, 10, 24, 24)
  document.body.appendChild(button)
  uninstall = installScreenTips(document)
  // the tip measures 80x24 once created
  vi.spyOn(HTMLDivElement.prototype, 'getBoundingClientRect').mockImplementation(function (
    this: HTMLDivElement,
  ) {
    return this.id === 'ui-screentip' ? rect(0, 0, 80, 24) : rect(0, 0, 0, 0)
  })
})

afterEach(() => {
  uninstall()
  button.remove()
  vi.restoreAllMocks()
  vi.useRealTimers()
})

it('places the tip below the mouse cursor, not under it', () => {
  hoverAt(button, 112, 22)
  vi.advanceTimersByTime(500)
  expect(tipEl().style.visibility).toBe('visible')
  // the default-size cursor hangs ~20px below its hotspot (y=22); the tip
  // starts just clear of it and no further away
  expect(parseInt(tipEl().style.top, 10)).toBe(22 + 24)
})

it('keeps the tip right under the control for keyboard focus', () => {
  button.dispatchEvent(new FocusEvent('focusin', { bubbles: true }))
  vi.advanceTimersByTime(500)
  expect(tipEl().style.visibility).toBe('visible')
  expect(tipEl().style.top).toBe(`${34 + 10}px`)
})

it('hangs the tip off the caption text, not off the taller button box', () => {
  // a tall ribbon button: box 10–75, one caption line ending at 52
  button.getBoundingClientRect = () => rect(100, 10, 60, 65)
  button.textContent = 'Paste'
  const proto = Range.prototype as unknown as { getBoundingClientRect?: () => DOMRect }
  const original = proto.getBoundingClientRect
  proto.getBoundingClientRect = () => rect(110, 39, 40, 13)
  try {
    button.dispatchEvent(new FocusEvent('focusin', { bubbles: true }))
    vi.advanceTimersByTime(500)
    expect(tipEl().style.top).toBe(`${52 + 10}px`)
  } finally {
    if (original) proto.getBoundingClientRect = original
    else delete proto.getBoundingClientRect
  }
})

it('flips the tip above the control when below would clip', () => {
  button.getBoundingClientRect = () => rect(100, 770, 24, 24)
  hoverAt(button, 112, 782)
  vi.advanceTimersByTime(500)
  expect(tipEl().style.top).toBe(`${770 - 24 - 6}px`)
})

it("hangs under a box-less control's children, not in the window's corner", () => {
  // the glyph half of a split button is laid out as display: contents: it
  // measures 0 x 0 at the origin, and its glyph and caption carry the box
  const split = document.createElement('button')
  split.setAttribute('data-tip', 'Genspark AI')
  split.getBoundingClientRect = () => rect(0, 0, 0, 0)
  const glyph = document.createElement('span')
  glyph.getBoundingClientRect = () => rect(200, 40, 32, 32)
  const caption = document.createElement('span')
  caption.getBoundingClientRect = () => rect(190, 76, 52, 14)
  split.append(glyph, caption)
  document.body.appendChild(split)
  try {
    hoverAt(glyph, 216, 56)
    vi.advanceTimersByTime(500)
    expect(tipEl().style.visibility).toBe('visible')
    // centred on the children's box (190..242), below its bottom edge (90)
    expect(tipEl().style.left).toBe('176px')
    expect(parseFloat(tipEl().style.top)).toBeGreaterThan(90)
  } finally {
    split.remove()
  }
})
