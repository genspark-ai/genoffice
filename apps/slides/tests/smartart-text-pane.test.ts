import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import type { GroupRenderNode } from '@genoffice/pptx-render'
import type { SmartArtEdit } from '../src/shared/ipc'
import { SmartArtTextPane } from '../src/renderer/components/SmartArtTextPane'
import { diagramOf, queuedEdit, type DiagramNode } from '../src/renderer/smartart-design'

const diagram = (texts: string[], ids: string[]): DiagramNode =>
  diagramOf({
    type: 'group',
    sourceId: 'd',
    children: [],
    smartArt: { layout: 'basicProcess', items: texts.map((text) => ({ text })), nodes: [], ids },
  } as unknown as GroupRenderNode)!

/** Type into a controlled input the way a browser does */
function type(input: HTMLInputElement, value: string): void {
  const set = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!
  set.call(input, value)
  input.dispatchEvent(new Event('input', { bubbles: true }))
}

describe('the Text Pane of a diagram', () => {
  let host: HTMLDivElement
  let root: Root
  beforeEach(() => {
    ;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true
    host = document.createElement('div')
    document.body.append(host)
    root = createRoot(host)
  })
  afterEach(() => {
    act(() => root.unmount())
    host.remove()
  })

  const show = (
    node: DiagramNode,
    edit: (e: SmartArtEdit) => Promise<{ node?: number[] } | null>,
    over: Partial<Parameters<typeof SmartArtTextPane>[0]> = {},
  ) => {
    const key = over.queueKey ?? '0:d'
    act(() =>
      root.render(
        createElement(SmartArtTextPane, {
          key,
          node,
          pick: null,
          frameRect: () => null,
          onPick: () => {},
          edit,
          focusRequest: null,
          onFocusHandled: () => {},
          queueKey: key,
          onClose: () => {},
          ...over,
        }),
      ),
    )
  }
  const inputs = () => [...host.querySelectorAll<HTMLInputElement>('.smartart-pane-line input')]

  it('lists the items and sends what is typed for the item it was typed into, by its id', async () => {
    vi.useFakeTimers()
    const sent: SmartArtEdit[] = []
    const edit = vi.fn(async (e: SmartArtEdit) => {
      sent.push(e)
      return {}
    })
    show(diagram(['One', 'Two'], ['a', 'b']), edit)
    expect(inputs().map((i) => i.value)).toEqual(['One', 'Two'])
    act(() => type(inputs()[1]!, 'Twice'))
    await act(async () => {
      await vi.advanceTimersByTimeAsync(300)
    })
    expect(sent).toEqual([{ kind: 'node', action: 'setText', node: [1], id: 'b', text: 'Twice' }])
    vi.useRealTimers()
  })

  it('an item of two paragraphs is one line of the pane, and typing elsewhere sends nothing for it', async () => {
    vi.useFakeTimers()
    const sent: SmartArtEdit[] = []
    const edit = vi.fn(async (e: SmartArtEdit) => {
      sent.push(e)
      return {}
    })
    show(diagram(['One', 'Two\nmore', 'Three\n'], ['a', 'b', 'c']), edit)
    expect(inputs().map((i) => i.value)).toEqual(['One', 'Two more', 'Three'])
    // what the pane shows for the item, typed back, is not other text
    act(() => type(inputs()[1]!, 'Two more!'))
    act(() => type(inputs()[1]!, 'Two more'))
    act(() => type(inputs()[0]!, 'Once'))
    await act(async () => {
      await vi.advanceTimersByTimeAsync(300)
    })
    expect(sent).toEqual([{ kind: 'node', action: 'setText', node: [0], id: 'a', text: 'Once' }])
    vi.useRealTimers()
  })

  it('a draft still waiting when the pane goes is sent after the edit in flight, to the item it was typed into', async () => {
    const order: string[] = []
    let finish!: () => void
    const structural = new Promise<void>((resolve) => (finish = resolve))
    const edit = vi.fn(async (e: SmartArtEdit) => {
      if (e.kind !== 'node') return null
      if (e.action === 'setText') order.push(`text ${e.id} ${e.text}`)
      return {}
    })
    show(diagram(['One', 'Two'], ['a', 'b']), edit)
    // a move of the first item is on its way: when it lands, Two is first and One second
    void queuedEdit('0:d', async () => {
      await structural
      order.push('move')
    })
    act(() => type(inputs()[1]!, 'Two!'))
    act(() => root.render(null))
    expect(order).toEqual([])
    finish()
    await act(async () => {
      await queuedEdit('0:d', async () => {})
    })
    // after the move, and named by the id of the item typed into: not by the place it had
    expect(order).toEqual(['move', 'text b Two!'])
    expect(edit).toHaveBeenLastCalledWith(
      expect.objectContaining({ action: 'setText', id: 'b', text: 'Two!' }),
    )
  })

  const idle = async () => null

  it('a pane that opens for another diagram takes no focus and picks no item', () => {
    const onPick = vi.fn()
    show(diagram(['One', 'Two'], ['a', 'b']), idle, { onPick })
    expect(host.contains(document.activeElement)).toBe(false)
    // the user selects another diagram while the pane toggle is on: a pane of its own mounts
    show(diagram(['Three', 'Four'], ['c', 'd']), idle, { onPick, queueKey: '0:e' })
    expect(inputs().map((i) => i.value)).toEqual(['Three', 'Four'])
    expect(host.contains(document.activeElement)).toBe(false)
    expect(onPick).not.toHaveBeenCalled()
  })

  it('a request for one diagram is left alone by the pane of another, and cleared once its own pane took it', () => {
    const onPick = vi.fn()
    const onFocusHandled = vi.fn()
    const request = { key: '0:d', path: [1] }
    show(diagram(['Three', 'Four'], ['c', 'd']), idle, {
      onPick,
      onFocusHandled,
      focusRequest: request,
      queueKey: '0:e',
    })
    expect(host.contains(document.activeElement)).toBe(false)
    expect(onPick).not.toHaveBeenCalled()
    expect(onFocusHandled).not.toHaveBeenCalled()
    show(diagram(['One', 'Two'], ['a', 'b']), idle, {
      onPick,
      onFocusHandled,
      focusRequest: request,
    })
    expect(document.activeElement).toBe(inputs()[1])
    expect(onPick).toHaveBeenLastCalledWith([1])
    expect(onFocusHandled).toHaveBeenCalledTimes(1)
  })

  it('a request made while the pane is open, as a double-click on a node makes, puts the caret in that item', () => {
    const onFocusHandled = vi.fn()
    const node = diagram(['One', 'Two', 'Three'], ['a', 'b', 'c'])
    show(node, idle, { onFocusHandled })
    expect(host.contains(document.activeElement)).toBe(false)
    show(node, idle, { onFocusHandled, focusRequest: { key: '0:d', path: [2] } })
    expect(document.activeElement).toBe(inputs()[2])
    expect(onFocusHandled).toHaveBeenCalledTimes(1)
    // cleared by its owner, it is not replayed
    show(node, idle, { onFocusHandled, focusRequest: null })
    expect(onFocusHandled).toHaveBeenCalledTimes(1)
  })

  it('a pane that goes with nothing typed, or with text the item already has, sends nothing', async () => {
    const edit = vi.fn(async () => ({}))
    const node = diagram(['One', 'Two'], ['a', 'b'])
    show(node, edit)
    act(() => root.render(null))
    show(node, edit)
    act(() => type(inputs()[0]!, 'One'))
    act(() => root.render(null))
    await act(async () => {
      await queuedEdit('0:d', async () => {})
    })
    expect(edit).not.toHaveBeenCalled()
  })
})
