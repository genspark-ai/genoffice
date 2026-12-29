/** @vitest-environment jsdom */
import { SortRangeCustomCommand } from '@univerjs/preset-sheets-sort'
import { act, createElement, isValidElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeAll, beforeEach, describe, expect, it, vi } from 'vitest'

import { installEngineConfirms, installEngineDialogs } from '../src/renderer/engine-dialogs'

/// The engine's markup: the backdrop and the card side by side in the body.
function openBox(content: string): { backdrop: HTMLElement; card: HTMLElement } {
  document.body.innerHTML = `<div class="univer-fixed univer-inset-0"></div>
    <div role="dialog" class="univer-max-w-lg" tabindex="-1">${content}</div>`
  return {
    backdrop: document.querySelector('.univer-inset-0')!,
    card: document.querySelector('[role="dialog"]')!,
  }
}
const BUTTONS = `<button data-u-comp="button">Cancel</button>
  <button data-u-comp="button" class="univer-bg-primary-600">OK</button>`

/// What the engine's focus trap sends when a box opens; true when it may pick a control itself.
const opened = (card: HTMLElement): boolean =>
  card.dispatchEvent(new CustomEvent('focusScope.autoFocusOnMount', { cancelable: true }))

describe('installEngineDialogs', () => {
  let remove: () => void
  beforeEach(() => {
    remove = installEngineDialogs()
  })
  afterEach(() => {
    remove()
    document.body.innerHTML = ''
  })

  it('keeps a press on the backdrop from the engine, which would close the box', () => {
    const { backdrop, card } = openBox(BUTTONS)
    const seen = vi.fn()
    document.addEventListener('pointerdown', seen)
    backdrop.dispatchEvent(new Event('pointerdown', { bubbles: true }))
    expect(seen).not.toHaveBeenCalled()
    card.dispatchEvent(new Event('pointerdown', { bubbles: true }))
    expect(seen).toHaveBeenCalledOnce()
    document.removeEventListener('pointerdown', seen)
  })

  it('focuses the primary button of a box that opens', () => {
    const { card } = openBox(BUTTONS)
    expect(opened(card)).toBe(false)
    expect(document.activeElement?.textContent).toBe('OK')
  })

  it('leaves a box with a text field, and one without buttons, to the engine', () => {
    expect(opened(openBox(`<div data-u-comp="input"><input /></div>${BUTTONS}`).card)).toBe(true)
    expect(opened(openBox('<p>Text</p>').card)).toBe(true)
  })

  it('leaves our own dialogs alone', () => {
    document.body.innerHTML = `<div role="dialog">${BUTTONS}</div>`
    expect(opened(document.querySelector('[role="dialog"]')!)).toBe(true)
  })
})

type Service = Parameters<typeof installEngineConfirms>[0]
/// Like the injector's: a method is bound to the service once, at its first use.
const lazyProxy = (service: object): Service => {
  const bound = new Map<PropertyKey, unknown>()
  return new Proxy(service, {
    get(target, key) {
      const value: unknown = Reflect.get(target, key)
      if (typeof value !== 'function') return value
      if (!bound.has(key)) bound.set(key, value.bind(target))
      return bound.get(key)
    },
  }) as Service
}
/// The engine's words by their keys.
const words = { t: (key: string): string => key }

describe('installEngineConfirms: the boxes that only tell something', () => {
  const opened = (options: Record<string, unknown>) => {
    const open = vi.fn((_params: unknown) => ({ dispose: () => {} }))
    class Confirms {
      open(params: unknown) {
        return open(params)
      }
    }
    const service = lazyProxy(new Confirms())
    installEngineConfirms(service, words)
    service.open(options)
    return open.mock.calls[0]![0] as { closable?: boolean; onClose?: () => void }
  }

  it('leaves a notice OK alone, and Escape answers like OK', () => {
    const onConfirm = vi.fn()
    const onClose = vi.fn()
    for (const id of ['sheetNameRepeatAlert', 'sort-range-check-error', 'sheet.confirm.hide-col']) {
      const box = opened({ id, cancelText: 'Cancel', onConfirm, onClose })
      expect(box.closable).toBe(false)
      box.onClose!()
    }
    expect(onConfirm).toHaveBeenCalledTimes(3)
    expect(onClose).not.toHaveBeenCalled()
  })

  it('tells the filter notice from the merge question with the same id', () => {
    const id = 'sheet.command.insert-range-move-down-confirm'
    expect(opened({ id }).closable).toBe(false)
    const question = { id, cancelText: 'Cancel' }
    expect(opened(question)).toBe(question)
  })

  it('leaves every other question its Cancel', () => {
    for (const id of [
      'genoffice.sheet-tab.delete',
      'sheet.merge.confirm',
      'extend-sort-range-dialog',
    ])
      expect(opened({ id, cancelText: 'Cancel' }).closable).toBeUndefined()
  })
})

describe('installEngineConfirms: the engine asks whether a sort takes in the data around', () => {
  interface Box {
    readonly id: string
    readonly children?: { readonly title?: unknown }
    readonly onConfirm: () => void
    readonly onClose: () => void
  }
  /// As the engine's own: `confirm` opens the box and resolves with its button.
  class Confirms {
    readonly boxes: Box[] = []
    open(params: Box) {
      this.boxes.push(params)
      return { dispose: () => {} }
    }
    confirm(params: Omit<Box, 'onConfirm' | 'onClose'>): Promise<boolean> {
      return new Promise((resolve) => {
        this.open({ ...params, onConfirm: () => resolve(true), onClose: () => resolve(false) })
      })
    }
  }
  type SortService = new (...services: unknown[]) => { showExtendConfirm(): Promise<string> }
  /// The engine's sort service. Its package keeps the class to itself; its command asks for it.
  let EngineSortService: SortService
  beforeAll(async () => {
    const accessor = {
      get(token: SortService) {
        EngineSortService = token
        return { triggerSortCustomize: () => false }
      },
    }
    await SortRangeCustomCommand.handler(accessor as never)
  })
  /// The engine asking, over our hook on its boxes.
  function ask() {
    const confirms = new Confirms()
    installEngineConfirms(lazyProxy(confirms), words)
    const engine = new EngineSortService(null, confirms, null, null, words, null)
    const answer = engine.showExtendConfirm()
    return { answer, box: confirms.boxes[0]! }
  }

  let root: Root | null = null
  beforeAll(() => {
    ;(globalThis as Record<string, unknown>).IS_REACT_ACT_ENVIRONMENT = true
  })
  afterEach(async () => {
    await act(async () => root?.unmount())
    root = null
    document.body.innerHTML = ''
  })
  async function show(box: Box): Promise<HTMLInputElement[]> {
    root = createRoot(document.body.appendChild(document.createElement('div')))
    await act(async () => root!.render(box.children!.title as React.ReactElement))
    return [...document.querySelectorAll<HTMLInputElement>('[data-u-comp="radio"] input')]
  }
  const pick = (radio: HTMLInputElement): Promise<void> => act(async () => radio.click())

  it('a plain OK extends, where the engine alone keeps the selection', async () => {
    const alone = new Confirms()
    const kept = new EngineSortService(null, alone, null, null, words, null).showExtendConfirm()
    alone.boxes[0]!.onConfirm()
    expect(await kept).toBe('keep')

    const { answer, box } = ask()
    box.onConfirm()
    expect(await answer).toBe('extend')
  })

  it('shows "extend" chosen, first, in the words of our Sort Warning', async () => {
    const { box } = ask()
    const [extend, keep] = await show(box)
    expect(extend!.checked).toBe(true)
    expect(keep!.checked).toBe(false)
    const key = 'sheets-sort-ui.dialog.sort-reminder'
    expect(document.body.textContent).toBe(`${key}-desc${key}-ext${key}-no`)
    expect(extend!.closest('label')!.textContent).toBe(`${key}-ext`)
    expect(keep!.closest('label')!.textContent).toBe(`${key}-no`)
  })

  it('keeping the selection can still be chosen, and changed back', async () => {
    const kept = ask()
    const [, keep] = await show(kept.box)
    await pick(keep!)
    expect(keep!.checked).toBe(true)
    kept.box.onConfirm()
    expect(await kept.answer).toBe('keep')
    await act(async () => root!.unmount())

    const back = ask()
    const radios = await show(back.box)
    await pick(radios[1]!)
    await pick(radios[0]!)
    expect(radios.map((radio) => radio.checked)).toEqual([true, false])
    back.box.onConfirm()
    expect(await back.answer).toBe('extend')
  })

  it('Cancel stays Cancel', async () => {
    const { answer, box } = ask()
    box.onClose()
    expect(await answer).toBe('cancel')
  })

  it('leaves a box of another make as the engine made it', () => {
    const id = 'extend-sort-range-dialog'
    const onChange = vi.fn()
    const other = [
      { id },
      { id, children: {} },
      { id, children: { title: 'Extend range sorting or keep range sorting?' } },
      { id, children: { title: createElement('div', { onChange: 'none' }) } },
      // the same content in another box is not the sort question
      { id: 'sheet.merge.confirm', children: { title: createElement('div', { onChange }) } },
    ]
    for (const options of other) {
      const confirms = new Confirms()
      const service = lazyProxy(confirms)
      installEngineConfirms(service, words)
      service.open(options)
      expect(confirms.boxes[0]).toBe(options)
    }
    expect(onChange).not.toHaveBeenCalled()
  })

  it('hands on the rest of the box as the engine made it', () => {
    const { box } = ask()
    expect(isValidElement(box.children?.title)).toBe(true)
    expect(box).toMatchObject({
      id: 'extend-sort-range-dialog',
      width: 400,
      title: { title: 'sheets-sort-ui.dialog.sort-reminder' },
      cancelText: 'sheets-sort-ui.dialog.cancel',
      confirmText: 'sheets-sort-ui.dialog.confirm',
    })
  })
})
