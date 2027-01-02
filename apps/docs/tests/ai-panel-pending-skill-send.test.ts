import { beforeAll, afterEach, describe, expect, it, vi } from 'vitest'
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { Editor } from '@tiptap/core'
import type {
  AgentStreamRequest,
  AgentStreamCallbacks,
  AgentTransport,
} from '@genoffice/agent-core'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { AiPanel } from '../src/renderer/ai/AiPanel'
import { t } from '../src/renderer/i18n/locale'
import { AI_PROVIDERS, type AiSettings } from '../src/shared/ipc'

const harness = vi.hoisted(() => ({
  calls: [] as AgentStreamRequest[],
  steps: [] as Array<(req: AgentStreamRequest, cb: AgentStreamCallbacks) => void>,
  skillText: vi.fn(),
}))
vi.mock('../src/renderer/ai/transport', () => ({
  createElectronTransport: (): AgentTransport => ({
    stream(req, cb) {
      harness.calls.push(structuredClone(req))
      const step = harness.steps.shift()
      queueMicrotask(() => (step ? step(req, cb) : cb.onError('Unexpected synthetic turn')))
      return { cancel: () => queueMicrotask(() => cb.onDone()) }
    },
  }),
}))
vi.mock('@genoffice/ui', async () => {
  const actual = await vi.importActual<typeof import('@genoffice/ui')>('@genoffice/ui')
  return {
    ...actual,
    AiSkillsMenu: ({ onToggle }: { onToggle: (name: string) => void }) =>
      createElement(
        'button',
        { type: 'button', 'aria-label': 'Attach synthetic skill', onClick: () => onToggle('slow') },
        'Skill',
      ),
  }
})
const settings: AiSettings = {
  provider: 'anthropic',
  providers: Object.fromEntries(
    AI_PROVIDERS.map((p) => [p.id, { apiKey: '', model: p.defaultModel }]),
  ) as AiSettings['providers'],
}
const source = 'Synthetic source paragraph. '.repeat(4) + 'QA_SOURCE_BUDGET: RUB 25000.'
const mounted: { root: Root; container: HTMLElement; editor: Editor }[] = []
let previousDesktop: unknown
beforeAll(() => {
  Element.prototype.scrollTo ??= () => {}
  ;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true
})
afterEach(() => {
  for (const { root, container, editor } of mounted.splice(0)) {
    act(() => root.unmount())
    container.remove()
    editor.destroy()
  }
  Object.defineProperty(window, 'desktop', { configurable: true, value: previousDesktop })
  harness.calls.length = 0
  harness.steps.length = 0
  harness.skillText.mockReset()
})
function mount() {
  previousDesktop = window.desktop
  Object.defineProperty(window, 'desktop', {
    configurable: true,
    value: {
      skillText: harness.skillText,
      skillsList: async () => [],
      aiGskStatus: async () => ({ loggedIn: false }),
    },
  })
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: {
      type: 'doc',
      content: [
        {
          type: 'docParagraph',
          attrs: { docxIndex: 0 },
          content: [{ type: 'text', text: source }],
        },
      ],
    },
  })
  const container = document.createElement('div')
  document.body.appendChild(container)
  const root = createRoot(container)
  act(() => root.render(createElement(AiPanel, { editor, blocks: [], settings, open: true })))
  mounted.push({ root, container, editor })
  return { container, editor }
}
function click(container: HTMLElement, label: string) {
  const b = Array.from(container.querySelectorAll<HTMLButtonElement>('button')).find(
    (b) => b.getAttribute('aria-label') === label,
  )
  expect(b, label).toBeDefined()
  act(() => b!.click())
}
function send(container: HTMLElement, value: string) {
  const textarea = container.querySelector<HTMLTextAreaElement>('.ai-input-box textarea')!
  expect(textarea).not.toBeNull()
  act(() => {
    Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, 'value')!.set!.call(
      textarea,
      value,
    )
    textarea.dispatchEvent(new Event('input', { bubbles: true }))
  })
  click(container, t('aiSend'))
}
async function flush() {
  await act(async () => {
    await new Promise((r) => setTimeout(r, 0))
  })
}
async function waitUntil(predicate: () => boolean) {
  for (let i = 0; i < 80 && !predicate(); i++) await flush()
  expect(predicate()).toBe(true)
}
function userText(r: AgentStreamRequest) {
  return r.messages
    .filter((m) => m.role === 'user')
    .map((m) => m.text)
    .join('\n')
}
const finish = (value: string) => (_req: AgentStreamRequest, cb: AgentStreamCallbacks) => {
  cb.onDelta(value)
  cb.onDone()
}

describe('Docs panel pending skill send', () => {
  it('dispatches once with the attached skill after preparation completes', async () => {
    const { container } = mount()
    let resolve!: (value: string) => void
    harness.skillText.mockImplementation(
      () =>
        new Promise<string>((r) => {
          resolve = r
        }),
    )
    click(container, 'Attach synthetic skill')
    send(container, 'NORMAL-A-50')
    await waitUntil(() => harness.skillText.mock.calls.length === 1)
    expect(harness.calls).toHaveLength(0)
    harness.steps.push(finish('Done'))
    act(() => resolve('NORMAL-SKILL-TEXT'))
    await waitUntil(() => harness.calls.length === 1)
    await flush()
    expect(harness.calls).toHaveLength(1)
    expect(userText(harness.calls[0])).toContain('NORMAL-A-50')
    expect(userText(harness.calls[0])).toContain('NORMAL-SKILL-TEXT')
  })
  it('a new chat invalidates a send still awaiting skill text', async () => {
    const { container } = mount()
    let resolve!: (value: string) => void
    harness.skillText.mockImplementation(
      () =>
        new Promise<string>((r) => {
          resolve = r
        }),
    )
    click(container, 'Attach synthetic skill')
    send(container, 'STALE-A-51')
    await waitUntil(() => harness.skillText.mock.calls.length === 1)
    click(container, t('aiNewChatTitle'))
    harness.steps.push(finish('B finished'), finish('Unexpected stale A finished'))
    send(container, 'ACCEPTED-B-52')
    await waitUntil(() => harness.calls.length === 1)
    await flush()
    act(() => resolve('STALE-SKILL-TEXT'))
    await flush()
    await flush()
    expect(harness.calls).toHaveLength(1)
    expect(userText(harness.calls[0])).toContain('ACCEPTED-B-52')
    expect(userText(harness.calls[0])).not.toContain('STALE-A-51')
  })
  it('stopping while skill text is pending prevents dispatch and the next send works', async () => {
    const { container } = mount()
    let resolve!: (value: string) => void
    harness.skillText.mockImplementation(
      () =>
        new Promise<string>((r) => {
          resolve = r
        }),
    )
    click(container, 'Attach synthetic skill')
    send(container, 'STOPPED-A-53')
    await waitUntil(() => harness.skillText.mock.calls.length === 1)
    click(container, t('aiStop'))
    act(() => resolve('STOPPED-SKILL-TEXT'))
    await flush()
    await flush()
    expect(harness.calls).toHaveLength(0)
    harness.steps.push(finish('Next finished'))
    send(container, 'NEXT-B-54')
    await waitUntil(() => harness.calls.length === 1)
    expect(userText(harness.calls[0])).toContain('NEXT-B-54')
    expect(userText(harness.calls[0])).not.toContain('STOPPED-A-53')
  })
})
