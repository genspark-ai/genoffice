// @vitest-environment jsdom
import { act, createElement, type ComponentProps } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'

const { streamText } = vi.hoisted(() => ({ streamText: vi.fn() }))
vi.mock('@genoffice/agent-core', async (original) => ({
  ...(await original<object>()),
  createIpcTransport: () => ({}),
  streamText,
}))

import { AiPanel } from '../src/renderer/ai/AiPanel'
import { applyReply } from '../src/renderer/ai/apply-reply'
import { replyStateOf, type ReplyState } from '../src/renderer/ai/reply-state'
import { changesBoard, drawingBegun, parseBoardReply } from '../src/renderer/ai/board-assistant'
import type { Board } from '../src/shared/board'

const MAP = {
  answer: 'Drawn.',
  groups: [],
  diagram: { layout: 'mindmap', nodes: [{ id: 'a', text: 'Speaking' }], edges: [] },
}
const says = (value: object) =>
  streamText.mockResolvedValueOnce({ status: 'complete', text: JSON.stringify(value) })

type Props = ComponentProps<typeof AiPanel>
let root: Root
let host: HTMLElement
let states: Map<Board, ReplyState>
let props: Props

const render = () => act(async () => root.render(createElement(AiPanel, props)))
const button = (name: string) =>
  [...host.querySelectorAll('button')].find(
    (item) => (item.textContent?.trim() || item.getAttribute('aria-label')) === name,
  )
const press = async (name: string) => {
  await act(async () => button(name)!.click())
  await render()
}
let nonce = 0
const ask = async () => {
  props = { ...props, asked: { text: 'make a mind map', nonce: ++nonce } }
  await render()
  await render()
}

beforeEach(() => {
  ;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true
  streamText.mockReset()
  states = new Map()
  host = document.body.appendChild(document.createElement('div'))
  root = createRoot(host)
  props = {
    api: {
      getSettings: async () => ({ provider: 'custom' }),
      setSettings: async () => {},
      onSettingsChanged: () => () => {},
      gskStatus: async () => ({ loggedIn: true }),
      onStream: () => () => {},
      stream: async () => {},
      cancel: async () => {},
    } as unknown as Props['api'],
    lang: 'en',
    open: true,
    hasModelSettings: false,
    board: { title: 'Board', shapes: [] },
    page: 'p1',
    selection: new Set(),
    view: () => undefined,
    onClose: () => {},
    onInsert: vi.fn(() => {
      const made = {} as Board
      states.set(made, 'latest')
      return { applied: true, rejected: [], made }
    }),
    whenFree: vi.fn(async () => {}),
    replyState: (made) => states.get(made)!,
    onUndo: vi.fn((made) => {
      if (states.get(made) !== 'latest') return false
      states.set(made, 'undone')
      return true
    }),
    onRedo: vi.fn((made) => {
      if (states.get(made) !== 'undone') return false
      states.set(made, 'latest')
      return true
    }),
  }
})
afterEach(async () => {
  await act(async () => root.unmount())
  host.remove()
})

describe('assistant replies on the board', () => {
  it('puts a drawing on the board as it arrives, and takes it back and returns it', async () => {
    says(MAP)
    await ask()
    expect(props.onInsert).toHaveBeenCalledTimes(1)
    await press('Revert changes')
    expect(button('Revert changes')).toBeUndefined()
    await press('Reapply')
    expect(props.onRedo).toHaveBeenCalledTimes(1)
    expect(props.onInsert).toHaveBeenCalledTimes(1)
    expect(button('Revert changes')).toBeDefined()
  })

  it('leaves an answer in text in the chat and says the board is unchanged', async () => {
    says({ answer: 'I drew a mind map.', groups: [] })
    await ask()
    expect(props.onInsert).not.toHaveBeenCalled()
    expect(host.textContent).toContain('The board is unchanged')
    await press('Insert into board')
    expect(props.onInsert).toHaveBeenCalledTimes(1)
  })

  it('replaces the last drawing when asked again', async () => {
    says(MAP)
    await ask()
    says({ ...MAP, answer: 'Another.' })
    await press('Regenerate')
    expect(props.onUndo).toHaveBeenCalledTimes(1)
    expect(props.onInsert).toHaveBeenCalledTimes(2)
    expect(host.textContent).not.toContain('Drawn.')
    expect(host.textContent).toContain('Another.')
  })

  it('keeps a drawing worked on since, with no Undo of its own, when asked again', async () => {
    says(MAP)
    await ask()
    for (const made of states.keys()) states.set(made, 'kept')
    await render()
    expect(button('Revert changes')).toBeUndefined()
    says({ ...MAP, answer: 'Another.' })
    await press('Regenerate')
    expect(host.textContent).toContain('Drawn.')
    expect(host.textContent).toContain('Another.')
  })

  it('returns the last drawing when the new one does not fit', async () => {
    says(MAP)
    await ask()
    vi.mocked(props.onInsert).mockReturnValueOnce(false)
    says({ ...MAP, answer: 'Another.' })
    await press('Regenerate')
    expect([...states.values()]).toEqual(['latest'])
    expect(host.textContent).toContain('Drawn.')
  })
})

it('offers no Reapply while earlier steps are to be redone first', async () => {
  says(MAP)
  await ask()
  for (const made of states.keys()) states.set(made, 'behind')
  await render()
  expect(button('Reapply')).toBeUndefined()
  expect(button('Revert changes')).toBeUndefined()
  says({ ...MAP, answer: 'Another.' })
  await press('Regenerate')
  expect(host.textContent).not.toContain('Drawn.')
})

it('knows where the board of a reply stands among the steps to redo', () => {
  const [before, made, later] = [{}, {}, {}] as Board[]
  const undone = new Set([made])
  expect(replyStateOf(made, made, new Set(), [])).toBe('latest')
  expect(replyStateOf(made, later, new Set(), [])).toBe('kept')
  expect(replyStateOf(made, before, undone, [{ board: later }, { board: made }])).toBe('undone')
  expect(replyStateOf(made, later, undone, [{ board: made }, { board: before }])).toBe('behind')
  // new work since took it out of the steps to redo: it can be put back as a new step
  expect(replyStateOf(made, later, undone, [])).toBe('undone')
})

it('puts an answer in text on the board as text', () => {
  const reply = parseBoardReply(JSON.stringify({ answer: 'Practise daily.', groups: [] }))
  let id = 0
  const outcome = applyReply(
    { title: 'Board', shapes: [] },
    reply,
    () => ({ x: 0, y: 0 }),
    () => `s${id++}`,
  )
  expect(outcome?.generated).toMatchObject([{ type: 'text', text: 'Practise daily.' }])
})

it('tells a reply for the board from an answer in text', () => {
  const reply = (value: object) => parseBoardReply(JSON.stringify(value))
  expect(changesBoard(reply(MAP))).toBe(true)
  expect(changesBoard(reply({ answer: 'x', ops: [{ op: 'delete', id: 'a' }] }))).toBe(true)
  expect(changesBoard(reply({ answer: 'x', groups: [], ops: [] }))).toBe(false)
  expect(drawingBegun('{"answer":"x","groups":[],"diagram":{')).toBe(true)
  expect(drawingBegun('{"answer":"x","groups":[')).toBe(false)
})
