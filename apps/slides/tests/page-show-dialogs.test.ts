import { act, createElement, type ReactElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import type { RenderSlide } from '@genoffice/pptx-render'
import { ExportVideoDialog } from '../src/renderer/components/ExportVideoDialog'
import { FindReplaceDialog } from '../src/renderer/components/FindReplaceDialog'
import { KeepInkDialog } from '../src/renderer/components/KeepInkDialog'
import { PrintDialog } from '../src/renderer/components/PrintDialog'
import { SetUpShowDialog } from '../src/renderer/components/SetUpShowDialog'
import { SlideSizeDialog } from '../src/renderer/components/SlideSizeDialog'

// drawing the slides needs a canvas, and the dialogs are what is tested
vi.mock('../src/renderer/export-render', () => ({ renderSlidesToPngBase64: async () => [] }))

;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true

const roots: Array<{ root: Root; container: HTMLElement }> = []
beforeEach(() => {
  vi.stubGlobal(
    'ResizeObserver',
    class {
      observe() {}
      disconnect() {}
    },
  )
  ;(window as unknown as { slidesApi: unknown }).slidesApi = {
    listPrinters: async () => [],
    notesPageFrames: async () => null,
    notesPageTexts: async () => [],
    handoutSetup: async () => null,
    handoutPageTexts: async () => null,
    getShowTiming: async () => ({ advanceMs: null, narrationIds: [] }),
  }
})
afterEach(() => {
  for (const { root, container } of roots.splice(0)) {
    act(() => root.unmount())
    container.remove()
  }
  vi.unstubAllGlobals()
})

async function mount(element: ReactElement) {
  const container = document.createElement('div')
  document.body.appendChild(container)
  const root = createRoot(container)
  await act(async () => root.render(element))
  roots.push({ root, container })
  return { container, render: (next: ReactElement) => act(async () => root.render(next)) }
}
const press = (key: string, el: EventTarget = window) =>
  act(() => void el.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true })))
const click = (el: Element | null) => act(() => (el as HTMLElement).click())
const type = (input: HTMLInputElement, value: string) =>
  act(async () => {
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(input, value)
    input.dispatchEvent(new Event('input', { bubbles: true }))
  })
const marked = (inputs: ArrayLike<HTMLInputElement>) =>
  Array.from(inputs, (input) => input.getAttribute('aria-invalid') === 'true')
const primary = (c: HTMLElement) => c.querySelector<HTMLButtonElement>('.modal-actions .primary')!

describe('Set Up Show', () => {
  const initial = {
    loop: false,
    showNarration: true,
    showAnimation: true,
    useTimings: true,
    range: null,
    customShow: null,
    type: 'speaker' as const,
  }
  const open = (onApply: (setup: unknown) => void) =>
    mount(
      createElement(SetUpShowDialog, {
        initial,
        slideCount: 5,
        customShows: [
          { id: '3', name: 'Short', slideIndices: [0] },
          { id: '4', name: 'Long', slideIndices: [0, 1] },
        ],
        onApply,
        onClose: vi.fn(),
      }),
    )

  it('From steps within the deck and Enter in it confirms', async () => {
    const onApply = vi.fn()
    const { container } = await open(onApply)
    const [from] = container.querySelectorAll<HTMLInputElement>('.setup-show-range [type="number"]')
    expect(from!.disabled).toBe(true)
    click(container.querySelectorAll('input[name="setup-slides"]')[1]!)
    click(container.querySelector('.setup-show-range [data-step="down"]'))
    expect(from!.value).toBe('1')
    click(container.querySelector('.setup-show-range [data-step="up"]'))
    expect(from!.value).toBe('2')
    press('Enter', from!)
    expect(onApply).toHaveBeenCalledWith({ ...initial, range: { start: 2, end: 5 } })
  })

  it('marks only the end of the range that is wrong', async () => {
    const { container } = await open(vi.fn())
    const ends = container.querySelectorAll<HTMLInputElement>('.setup-show-range [type="number"]')
    click(container.querySelectorAll('input[name="setup-slides"]')[1]!)
    await type(ends[0]!, '99')
    expect(marked(ends)).toEqual([true, false])
    expect(primary(container).disabled).toBe(true)
    await type(ends[0]!, '4')
    await type(ends[1]!, '2')
    expect(marked(ends)).toEqual([true, true])
    click(container.querySelectorAll('input[name="setup-slides"]')[0]!)
    expect(marked(ends)).toEqual([false, false])
  })

  it('a custom show is picked from the list beside its radio', async () => {
    const onApply = vi.fn()
    const { container } = await open(onApply)
    const list = container.querySelector<HTMLButtonElement>('.setup-show-range .gs-dd-btn')!
    expect(list.disabled).toBe(true)
    click(container.querySelectorAll('input[name="setup-slides"]')[2]!)
    click(list)
    click(container.querySelector('[role="option"][data-value="4"]'))
    click(primary(container))
    expect(onApply).toHaveBeenCalledWith({ ...initial, customShow: 4 })
  })
})

describe('Custom Slide Size', () => {
  const open = async (cx: number, onApply = vi.fn()) => {
    const { container } = await mount(
      createElement(SlideSizeDialog, {
        initial: { cx, cy: 6858000 },
        defaultUnit: 'cm' as const,
        onApply,
        onClose: vi.fn(),
      }),
    )
    return { container, onApply }
  }

  it('an untouched field keeps its exact size; the arrows step the shown unit', async () => {
    const { container, onApply } = await open(12192000)
    click(primary(container))
    expect(onApply).toHaveBeenLastCalledWith(12192000, 6858000)
    click(container.querySelector('[data-step="up"]'))
    expect(container.querySelector<HTMLInputElement>('.spin-field input')!.value).toBe('33.9')
    click(primary(container))
    expect(onApply).toHaveBeenLastCalledWith(12204000, 6858000)
  })

  it('a preset keeps the orientation, and the other orientation swaps the sides', async () => {
    const { container, onApply } = await open(12192000)
    const list = container.querySelector<HTMLButtonElement>('.gs-dd-btn')!
    expect(list.dataset.value).toBe('16:9')
    const [portrait] = container.querySelectorAll('input[name="slide-orientation"]')
    click(portrait!)
    click(primary(container))
    expect(onApply).toHaveBeenLastCalledWith(6858000, 12192000)
    click(list)
    click(container.querySelector('[role="option"][data-value="4:3"]'))
    click(primary(container))
    expect(onApply).toHaveBeenLastCalledWith(6858000, 9144000)
  })

  it('picking the preset it already shows keeps the exact size', async () => {
    const { container, onApply } = await open(12190413)
    const list = container.querySelector<HTMLButtonElement>('.gs-dd-btn')!
    expect(list.dataset.value).toBe('16:9')
    click(list)
    click(container.querySelector('[role="option"][data-value="16:9"]'))
    click(primary(container))
    expect(onApply).toHaveBeenLastCalledWith(12190413, 6858000)
  })

  it('the arrows stop at one inch', async () => {
    const { container, onApply } = await open(914400)
    click(container.querySelector('[data-step="down"]'))
    click(primary(container))
    expect(onApply).toHaveBeenLastCalledWith(914400, 6858000)
  })
})

describe('Print', () => {
  const print = (covered: boolean, onClose: () => void, slides: RenderSlide[] = []) =>
    createElement(PrintDialog, {
      slides,
      images: new Map(),
      current: 0,
      selectedSlides: [],
      customShows: [],
      content: CONTENT,
      covered,
      onHeaderFooter: vi.fn(),
      handoutPerPage: null,
      onClose,
      setStatus: vi.fn(),
    })
  const CONTENT = {}

  it('marks only the end of the range that is wrong', async () => {
    const slides = [1, 2, 3].map(
      () => ({ widthPx: 1280, heightPx: 720, nodes: [] }) as unknown as RenderSlide,
    )
    const { container } = await mount(print(false, vi.fn(), slides))
    const ends = container.querySelectorAll<HTMLInputElement>('.print-range-fromto input')
    click(container.querySelector('input[name="print-range"][value="range"]'))
    await type(ends[0]!, '99')
    expect(marked(ends)).toEqual([true, false])
    await type(ends[0]!, '1')
    await type(ends[1]!, '')
    expect(marked(ends)).toEqual([false, true])
    await type(ends[0]!, '3')
    await type(ends[1]!, '2')
    expect(marked(ends)).toEqual([true, true])
  })

  it('leaves Escape to the dialog opened over it, then takes it again', async () => {
    const onClose = vi.fn()
    const over = vi.fn()
    const { container, render } = await mount(print(false, onClose))
    await render(print(true, onClose))
    expect(container.querySelector<HTMLElement>('.modal-backdrop')!.style.display).toBe('none')
    const top = await mount(createElement(KeepInkDialog, { onKeep: vi.fn(), onDiscard: over }))
    press('Escape')
    expect(over).toHaveBeenCalledTimes(1)
    expect(onClose).not.toHaveBeenCalled()
    await top.render(createElement('div'))
    await render(print(false, onClose))
    press('Escape')
    expect(onClose).toHaveBeenCalledTimes(1)
  })
})

describe('Export as Video', () => {
  it('Escape closes the options but does not stop a running export; Cancel does', async () => {
    const onClose = vi.fn()
    let signal: AbortSignal | undefined
    const { container } = await mount(
      createElement(ExportVideoDialog, {
        slideCount: 1,
        run: (_o, _p, s) => {
          signal = s
          return new Promise(() => {})
        },
        onClose,
      }),
    )
    press('Escape')
    expect(onClose).toHaveBeenCalledTimes(1)
    click(primary(container))
    press('Escape')
    expect(signal!.aborted).toBe(false)
    expect(onClose).toHaveBeenCalledTimes(1)
    click(container.querySelector('.modal-actions button'))
    expect(signal!.aborted).toBe(true)
  })
})

describe('Enter that confirms a dialog', () => {
  // the dialog is gone by the time the key reaches the window, where it would open the shape behind
  it.each([
    [
      'Set Up Show',
      createElement(SetUpShowDialog, {
        initial: {
          type: 'speaker',
          loop: false,
          showNarration: true,
          showAnimation: true,
          useTimings: true,
          range: null,
          customShow: null,
        },
        slideCount: 5,
        customShows: [],
        onApply: () => {},
        onClose: () => {},
      }),
      'input[type="radio"]',
    ],
    [
      'Export as Video',
      createElement(ExportVideoDialog, {
        slideCount: 1,
        run: () => new Promise<never>(() => {}),
        onClose: () => {},
      }),
      'input',
    ],
  ])('%s keeps the key to itself', async (_name, element, field) => {
    const { container } = await mount(element)
    const enter = new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true })
    act(() => void container.querySelector(field)!.dispatchEvent(enter))
    expect(enter.defaultPrevented).toBe(true)
  })
})

describe('Find and Replace', () => {
  it('floats without a backdrop, keeps focus in Find and closes on Escape', async () => {
    const onClose = vi.fn()
    const { container } = await mount(
      createElement(FindReplaceDialog, {
        slides: [],
        onNavigate: vi.fn(),
        onReplaced: vi.fn(),
        onClose,
      }),
    )
    expect(container.querySelector('.modal-backdrop')).toBeNull()
    const card = container.querySelector('[role="dialog"]')!
    expect(card.hasAttribute('aria-modal')).toBe(false)
    expect(document.activeElement).toBe(card.querySelector('input'))
    press('Escape', document.activeElement!)
    expect(onClose).toHaveBeenCalledTimes(1)
  })
})
