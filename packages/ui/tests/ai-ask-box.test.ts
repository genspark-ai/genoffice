/** @vitest-environment jsdom */
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { AiAskBox, aiAskPosition, aiAskStartsRtl, type AiAskBoxProps } from '../src/AiAskBox'

;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true

let host: HTMLDivElement
let root: Root

beforeEach(() => {
  host = document.createElement('div')
  document.body.append(host)
  root = createRoot(host)
})
afterEach(() => {
  act(() => root.unmount())
  host.remove()
  document.documentElement.dir = ''
})

function mount(over: Partial<AiAskBoxProps> = {}) {
  const props = {
    anchor: { left: 100, top: 100, right: 200, bottom: 120 },
    label: 'About the text',
    placeholder: 'Describe',
    sendLabel: 'Send',
    maxLength: 500,
    actions: [
      { icon: 'polish' as const, label: 'Polish', prompt: 'Polish this passage' },
      { icon: 'image' as const, label: 'Replace image', prompt: 'Replace image', fill: true },
    ],
    onSend: vi.fn(),
    onDraft: vi.fn(),
    onClose: vi.fn(),
    ...over,
  }
  act(() => root.render(createElement(AiAskBox, props)))
  return props
}

const field = () => host.querySelector<HTMLInputElement>('.ai-ask-pop-input')!
const items = () => [...host.querySelectorAll<HTMLButtonElement>('.ai-ask-item')]
const type = (value: string) =>
  act(() => {
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(field(), value)
    field().dispatchEvent(new Event('input', { bubbles: true }))
  })
const press = (key: string) =>
  act(() => {
    field().dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true }))
  })
const pressOutside = () =>
  act(() => {
    document.body.dispatchEvent(new Event('pointerdown', { bubbles: true }))
  })

describe('AiAskBox', () => {
  it('names the dialog, focuses the field and shows no title', () => {
    mount()
    expect(host.querySelector('[role="dialog"]')!.getAttribute('aria-label')).toBe('About the text')
    expect(document.activeElement).toBe(field())
    expect(host.textContent).toBe('PolishReplace image')
  })

  it('runs a quick action with its full instruction, or fills the field with it', () => {
    const props = mount()
    act(() => items()[0]!.click())
    expect(props.onSend).toHaveBeenCalledWith('Polish this passage')
    act(() => items()[1]!.click())
    expect(props.onSend).toHaveBeenCalledTimes(1)
    expect(field().value).toBe('Replace image')
  })

  it('offers no queue where the editor has none', () => {
    mount()
    type('shorter')
    expect(items()).toHaveLength(0)
  })

  it('sends on Enter, reports the draft and clears it', () => {
    const props = mount()
    type(' shorter ')
    expect(props.onDraft).toHaveBeenLastCalledWith('shorter')
    press('Enter')
    expect(props.onSend).toHaveBeenCalledWith('shorter')
    expect(props.onDraft).toHaveBeenLastCalledWith('')
  })

  it('only closes on an outside press and on Escape', () => {
    const props = mount()
    type('later')
    pressOutside()
    press('Escape')
    expect(props.onClose).toHaveBeenCalledTimes(2)
    expect(props.onSend).not.toHaveBeenCalled()
    expect(props.onDraft).toHaveBeenLastCalledWith('later')
  })

  it('saves an edited queue item on an outside press', () => {
    const edit = {
      deleteLabel: 'Delete',
      updateLabel: 'Update',
      onDelete: vi.fn(),
      onUpdate: vi.fn(),
    }
    const props = mount({ edit, initialText: 'old' })
    type('new')
    pressOutside()
    expect(edit.onUpdate).toHaveBeenCalledWith('new')
    expect(props.onDraft).not.toHaveBeenCalled()
  })

  it('closes on a window blur only where asked to', () => {
    const plain = mount()
    act(() => void window.dispatchEvent(new Event('blur')))
    expect(plain.onClose).not.toHaveBeenCalled()
    const framed = mount({ closeOnBlur: true })
    act(() => void window.dispatchEvent(new Event('blur')))
    expect(framed.onClose).toHaveBeenCalledTimes(1)
  })
})

describe('aiAskPosition', () => {
  const view = { width: 1000, height: 600 }
  const at = (left: number, top: number) => ({ left, top, right: left + 400, bottom: top + 20 })

  it('lines up with the start edge, mirrored for right-to-left', () => {
    expect(aiAskPosition(at(100, 100), 200, view)).toEqual({ left: 100, top: 128 })
    expect(aiAskPosition(at(100, 100), 200, view, true)).toEqual({ left: 180, top: 128 })
  })

  it('stays in the window and flips above', () => {
    expect(aiAskPosition(at(900, 500), 200, view)).toEqual({ left: 672, top: 292 })
  })

  it('stays inside the band when the anchor fills it', () => {
    const tall = { left: 0, top: 100, right: 900, bottom: 580 }
    expect(aiAskPosition(tall, 200, view, false, { top: 100, bottom: 580 }).top).toBe(108)
  })
})

it('reads the direction off the first letter, else off the interface', () => {
  expect(aiAskStartsRtl('12 שלום')).toBe(true)
  expect(aiAskStartsRtl('Hello שלום')).toBe(false)
  expect(aiAskStartsRtl('123')).toBe(false)
  document.documentElement.dir = 'rtl'
  expect(aiAskStartsRtl('')).toBe(true)
})
