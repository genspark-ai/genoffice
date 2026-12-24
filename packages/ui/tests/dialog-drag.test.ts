/** @vitest-environment jsdom */
import { afterEach, beforeEach, expect, it, vi } from 'vitest'
import { installDialogDrag } from '../src/dialog-drag'

const VIEW = { width: 1000, height: 800 }
const CARD = { left: 300, top: 200, width: 400, height: 300 }

let uninstall: () => void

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

/** jsdom has no layout: the card sits at CARD plus its inline offset, its title 20-50px down */
function mount(backdrop: string, card: string, title: string): Record<string, HTMLElement> {
  document.body.innerHTML = `<div class="${backdrop}"><div class="${card}">${title}<input /></div></div>`
  const mask = document.body.firstElementChild as HTMLElement
  const box = mask.firstElementChild as HTMLElement
  const head = box.firstElementChild as HTMLElement
  const at = () => ({
    left: CARD.left + (parseFloat(box.style.left) || 0),
    top: CARD.top + (parseFloat(box.style.top) || 0),
  })
  mask.getBoundingClientRect = () => rect(0, 0, VIEW.width, VIEW.height)
  box.getBoundingClientRect = () => rect(at().left, at().top, CARD.width, CARD.height)
  head.getBoundingClientRect = () => rect(at().left + 20, at().top + 20, 360, 30)
  return { mask, box, head, input: box.querySelector('input')! }
}

function fire(target: Element, type: string, x: number, y: number): MouseEvent {
  const event = new MouseEvent(type, { bubbles: true, cancelable: true, clientX: x, clientY: y })
  Object.assign(event, { pointerId: 1, isPrimary: true })
  target.dispatchEvent(event)
  return event
}

function drag(target: Element, from: [number, number], to: [number, number]): void {
  fire(target, 'pointerdown', ...from)
  fire(target, 'pointermove', ...to)
  fire(target, 'pointerup', ...to)
}

beforeEach(() => {
  vi.useFakeTimers()
  uninstall = installDialogDrag()
})

afterEach(() => {
  uninstall()
  document.body.innerHTML = ''
  vi.useRealTimers()
})

it.each([
  ['modal-backdrop', 'modal font-dialog', '<h2>Font</h2>'],
  ['dialog-backdrop', 'format-cells-dialog', '<header>Format Cells</header>'],
  ['pdf-modal-mask', 'pdf-modal', '<div class="pdf-modal-title">Print</div>'],
  ['modal-overlay', 'modal', '<h3>Delete</h3>'],
  ['gs-imgdlg-mask', 'gs-imgdlg', '<div class="gs-imgdlg-title">Crop</div>'],
  ['redact-dialog', 'redact-dialog-card', '<h2 class="redact-dialog-title">Redact</h2>'],
])('moves a %s dialog by its title', (backdrop, card, title) => {
  const { box, head } = mount(backdrop, card, title)
  drag(head!, [400, 230], [450, 260])
  expect([box!.style.left, box!.style.top]).toEqual(['50px', '30px'])
  // a second drag goes on from there
  drag(head!, [450, 260], [440, 260])
  expect([box!.style.left, box!.style.top]).toEqual(['40px', '30px'])
})

it('moves a dialog that floats without a backdrop, whose card takes focus itself', () => {
  document.body.innerHTML =
    '<div class="dialog-floating"><div role="dialog" tabindex="-1"><header>Arguments</header></div></div>'
  const box = document.body.firstElementChild as HTMLElement
  const head = box.querySelector('header')!
  box.getBoundingClientRect = () => rect(CARD.left, CARD.top, CARD.width, CARD.height)
  head.getBoundingClientRect = () => rect(CARD.left, CARD.top, CARD.width, 40)
  Object.assign(window, {
    DOMRect: class {
      constructor(x: number, y: number, w: number, h: number) {
        return rect(x, y, w, h)
      }
    },
  })
  drag(head, [400, 220], [450, 250])
  expect([box.style.left, box.style.top]).toEqual(['350px', '230px'])
})

it('leaves fields, and the card below the title, alone', () => {
  const { box, head, input } = mount('modal-backdrop', 'modal', '<h2>Font <button>x</button></h2>')
  drag(input!, [400, 230], [450, 260])
  drag(head!.querySelector('button')!, [400, 230], [450, 260])
  drag(box!, [400, 300], [450, 330])
  expect(box!.style.left).toBe('')
})

it('treats a still press as a click', () => {
  const { box, head } = mount('modal-backdrop', 'modal', '<h2>Font</h2>')
  drag(head!, [400, 230], [401, 231])
  expect(box!.style.left).toBe('')
})

it('keeps the title strip reachable', () => {
  const { box, head } = mount('modal-backdrop', 'modal', '<h2>Font</h2>')
  drag(head!, [400, 230], [-4000, -4000])
  let at = box!.getBoundingClientRect()
  expect([at.right, at.top]).toEqual([120, 0])
  drag(head!, [100, 30], [4000, 4000])
  at = box!.getBoundingClientRect()
  expect([at.left, at.top]).toEqual([VIEW.width - 120, VIEW.height - 50])
})

it('does not close the dialog when the drag ends over the backdrop', () => {
  const { mask, head } = mount('dialog-backdrop', 'format-cells-dialog', '<header>Cells</header>')
  const close = vi.fn()
  mask!.addEventListener('click', close)
  drag(head!, [400, 230], [450, 260])
  fire(mask!, 'click', 450, 260)
  expect(close).not.toHaveBeenCalled()
  vi.runAllTimers()
  fire(mask!, 'click', 10, 10)
  expect(close).toHaveBeenCalledTimes(1)
})
