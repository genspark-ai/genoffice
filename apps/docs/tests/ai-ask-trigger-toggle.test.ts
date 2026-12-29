/**
 * Settings > "show the AI-edit chip on selection" gates the floating trigger
 * in the Docs window. The chip must disappear immediately when the switch is
 * turned off, and turning it back on must recompute the position instead of
 * resurrecting the stale one left over from before the toggle.
 */
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import type { Editor } from '@tiptap/core'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { applyAiPanelPrefs } from '@genoffice/ui'
import { AiAskPopover } from '../src/renderer/components/AiAskPopover'

let coords: { left: number; right: number; top: number; bottom: number }
let listeners: Map<string, () => void>
let noop: () => void
let sent: string[]
let queued: string[]

function makeEditor(): Editor {
  const tr: Record<string, unknown> = {}
  tr.setMeta = () => tr
  const state = {
    selection: { empty: false, from: 1, to: 5 },
    doc: { textBetween: () => '\u673aIF\u6539' },
    tr,
  }
  const listenersMap = listeners
  return {
    state,
    isFocused: true,
    isDestroyed: false,
    view: {
      coordsAtPos: () => coords,
      dispatch: noop,
    },
    on: (event: string, handler: () => void) => listenersMap.set(event, handler),
    off: (event: string) => listenersMap.delete(event),
  } as unknown as Editor
}

let host: HTMLDivElement
let root: Root
let editor: Editor

const chip = (): HTMLButtonElement | null =>
  host.querySelector<HTMLButtonElement>('.ai-ask-trigger')

function mount(): void {
  host = document.createElement('div')
  document.body.append(host)
  root = createRoot(host)
  editor = makeEditor()
  act(() =>
    root.render(
      createElement(AiAskPopover, {
        editor,
        queueFull: false,
        getItem: () => undefined,
        onSendNow: (text: string) => sent.push(text),
        onQueueAdd: (text: string) => queued.push(text),
        onQueueUpdate: noop,
        onQueueRemove: noop,
      }),
    ),
  )
}

beforeEach(() => {
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
  applyAiPanelPrefs({})
  coords = { left: 10, right: 20, top: 30, bottom: 45 }
  listeners = new Map()
  noop = () => {}
  sent = []
  queued = []
})

afterEach(() => {
  act(() => root.unmount())
  host.remove()
  applyAiPanelPrefs({})
  vi.unstubAllGlobals()
})

describe('AiAskPopover selection trigger switch', () => {
  it('shows the chip next to the selection while the switch is on', () => {
    mount()
    expect(chip()).not.toBeNull()
    expect(chip()!.style.left).toBe('26px')
    expect(chip()!.style.top).toBe('49px')
  })

  it('hides the chip as soon as the switch is turned off', () => {
    mount()
    expect(chip()).not.toBeNull()
    act(() => applyAiPanelPrefs({ showAiAskTrigger: false }))
    expect(chip()).toBeNull()
  })

  it('does not show the chip at all when the switch starts off', () => {
    act(() => applyAiPanelPrefs({ showAiAskTrigger: false }))
    mount()
    expect(chip()).toBeNull()
  })

  it('recomputes the position when the switch is turned back on', () => {
    mount()
    act(() => applyAiPanelPrefs({ showAiAskTrigger: false }))
    coords = { left: 200, right: 210, top: 300, bottom: 315 }
    act(() => applyAiPanelPrefs({ showAiAskTrigger: true }))
    expect(chip()).not.toBeNull()
    expect(chip()!.style.left).toBe('216px')
    expect(chip()!.style.top).toBe('319px')
  })

  it('dismisses a chip-opened popover when the switch is turned off', () => {
    mount()
    act(() => chip()!.click())
    expect(host.querySelector('.ai-ask-pop')).not.toBeNull()
    act(() => applyAiPanelPrefs({ showAiAskTrigger: false }))
    expect(host.querySelector('.ai-ask-pop')).toBeNull()
  })
})

describe('AiAskPopover menu', () => {
  const field = () => host.querySelector<HTMLInputElement>('.ai-ask-pop-input')!
  const type = (value: string) =>
    act(() => {
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(
        field(),
        value,
      )
      field().dispatchEvent(new Event('input', { bubbles: true }))
    })
  const open = () => act(() => chip()!.click())

  it('runs a quick action at once', () => {
    mount()
    open()
    act(() => host.querySelector<HTMLButtonElement>('.ai-ask-item')!.click())
    expect(sent).toHaveLength(1)
    expect(queued).toEqual([])
    expect(host.querySelector('.ai-ask-pop')).toBeNull()
  })

  it('sends on Enter and queues only when asked to', () => {
    mount()
    open()
    type('shorter')
    act(() => {
      field().dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }))
    })
    expect(sent).toEqual(['shorter'])
    act(() => listeners.get('selectionUpdate')!())
    open()
    type('later')
    act(() => host.querySelector<HTMLButtonElement>('.ai-ask-queue')!.click())
    expect(queued).toEqual(['later'])
    expect(sent).toHaveLength(1)
  })

  it('keeps an unsent note as a draft on an outside click', () => {
    mount()
    open()
    type('draft')
    act(() => {
      document.body.dispatchEvent(new Event('pointerdown', { bubbles: true }))
    })
    expect(host.querySelector('.ai-ask-pop')).toBeNull()
    expect([...sent, ...queued]).toEqual([])
    act(() => listeners.get('selectionUpdate')!())
    open()
    expect(field().value).toBe('draft')
  })
})
