// @vitest-environment jsdom
import { act, createElement, type ComponentProps } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'

const { streamText, attachPicture } = vi.hoisted(() => ({
  streamText: vi.fn(),
  attachPicture: vi.fn(),
}))
vi.mock('@genoffice/agent-core', async (original) => ({
  ...(await original<object>()),
  createIpcTransport: () => ({}),
  streamText,
}))
// jsdom decodes no pictures; the reading itself is covered by the e2e
vi.mock('../../../packages/ui/src/attached-picture', async (original) => ({
  ...(await original<object>()),
  attachPicture,
}))

import { AiPanel } from '../src/renderer/ai/AiPanel'

const SEES = { provider: 'openai', providers: { openai: { apiKey: 'k', model: 'gpt-6.1-terra' } } }
const TEXT_ONLY = { provider: 'glm', providers: { glm: { apiKey: 'k', model: 'glm-5.2' } } }

let root: Root
let host: HTMLElement
let settings: object
let settingsChanged: (() => void)[]
let number = 0

const settle = () => act(async () => void (await new Promise((done) => setTimeout(done, 0))))
const textarea = () => host.querySelector('textarea')!
const thumbs = () => host.querySelectorAll('.ai-composer .ai-picture')
const notice = () => host.querySelector('.ai-pictures-notice')?.textContent ?? ''
const paste = async (...names: string[]) => {
  const event = new Event('paste', { bubbles: true, cancelable: true })
  Object.assign(event, {
    clipboardData: {
      files: names.map((name) => new File(['x'], name, { type: 'image/png' })),
      getData: () => '',
    },
  })
  await act(async () => void textarea().dispatchEvent(event))
  await settle()
  return event
}
const send = async (text: string) => {
  await act(async () => {
    Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, 'value')!.set!.call(
      textarea(),
      text,
    )
    textarea().dispatchEvent(new Event('input', { bubbles: true }))
  })
  await act(
    async () =>
      void textarea().dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true })),
  )
  await settle()
}
const sent = (call: number) => streamText.mock.calls[call]![0]
const names = (call: number) =>
  (sent(call).images ?? []).map((image: { base64: string }) => image.base64)

beforeEach(async () => {
  ;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true
  streamText.mockReset()
  streamText.mockResolvedValue({
    status: 'complete',
    text: JSON.stringify({ answer: 'Seen.', groups: [] }),
  })
  attachPicture.mockReset()
  attachPicture.mockImplementation(async (file: File) => {
    if (file.name.startsWith('bad')) throw new Error('Not a picture')
    return {
      id: String(++number),
      name: file.name,
      sizeBytes: 1,
      image: { base64: file.name, mime: 'image/png' },
    }
  })
  settings = SEES
  settingsChanged = []
  host = document.body.appendChild(document.createElement('div'))
  root = createRoot(host)
  const props = {
    api: {
      getSettings: async () => settings,
      setSettings: async () => {},
      onSettingsChanged: (listener: () => void) => {
        settingsChanged.push(listener)
        return () => {}
      },
      gskStatus: async () => ({ loggedIn: true }),
      skillsList: async () => [{ name: 'brand', description: 'Brand rules' }],
      skillText: async (name: string) => `Draw in ${name} colours.`,
      openSkillsSettings: async () => {},
      onStream: () => () => {},
      stream: async () => {},
      cancel: async () => {},
    },
    lang: 'en',
    open: true,
    hasModelSettings: false,
    board: { title: 'Board', shapes: [] },
    page: 'p1',
    selection: new Set(),
    view: () => undefined,
    onClose: () => {},
    onInsert: () => false,
    whenFree: async () => {},
    replyState: () => 'kept',
    onUndo: () => false,
    onRedo: () => false,
  } as unknown as ComponentProps<typeof AiPanel>
  await act(async () => root.render(createElement(AiPanel, props)))
})
afterEach(async () => {
  await act(async () => root.unmount())
  host.remove()
})

describe('pictures pasted into the message box', () => {
  it('stand over the text, can be taken out, and go with the message', async () => {
    const event = await paste('a.png', 'b.png')
    expect(event.defaultPrevented).toBe(true)
    expect(thumbs()).toHaveLength(2)
    await act(async () => thumbs()[0]!.querySelector('button')!.click())
    expect(thumbs()).toHaveLength(1)
    await send('What is this?')
    expect(names(0)).toEqual(['b.png'])
    expect(JSON.parse(sent(0).user).attached).toBe(1)
    expect(thumbs()).toHaveLength(0)
    expect(host.querySelectorAll('.ai-msg-user .ai-pictures-sent img')).toHaveLength(1)
  })

  it('go along with a follow-up, ahead of its own', async () => {
    await paste('a.png')
    await send('What is this?')
    await paste('b.png')
    await send('And this?')
    expect(names(1)).toEqual(['a.png', 'b.png'])
    expect(JSON.parse(sent(1).user)).toMatchObject({ attached: 1, attachedEarlier: 1 })
  })

  it('are not sent to a model that reads text alone, and it says so', async () => {
    settings = TEXT_ONLY
    await paste('a.png')
    expect(notice()).toContain('cannot read images')
    await send('What is this?')
    expect(streamText).not.toHaveBeenCalled()
    expect(host.querySelector('[role=alert]')!.textContent).toContain('cannot read images')
    // with another model chosen, Retry sends the same message with its picture
    settings = SEES
    await act(async () => host.querySelector<HTMLElement>('[aria-label=Retry]')!.click())
    await settle()
    expect(names(0)).toEqual(['a.png'])
  })

  it('take the notice back once a model that sees is chosen', async () => {
    settings = TEXT_ONLY
    await paste('a.png')
    settings = SEES
    await act(async () => settingsChanged.forEach((changed) => changed()))
    expect(notice()).toBe('')
  })

  it('are not dropped in silence when the endpoint refuses them', async () => {
    streamText.mockResolvedValue({
      status: 'error',
      error: 'This model does not support image input.',
    })
    await paste('a.png')
    await send('What is this?')
    expect(streamText).toHaveBeenCalledTimes(1)
    expect(host.querySelector('[role=alert]')!.textContent).toContain('cannot read images')
  })

  it('keep the message in the box until they are read', async () => {
    let read = (_: object) => {}
    attachPicture.mockReturnValueOnce(new Promise((resolve) => (read = resolve)))
    await paste('slow.png')
    expect(host.querySelectorAll('.ai-picture-reading')).toHaveLength(1)
    await send('What is this?')
    expect(streamText).not.toHaveBeenCalled()
    await act(async () =>
      read({
        id: 'slow',
        name: 'slow.png',
        sizeBytes: 1,
        image: { base64: 'slow.png', mime: 'image/png' },
      }),
    )
    await settle()
    expect(streamText).not.toHaveBeenCalled()
    expect(textarea().value).toBe('What is this?')
    await send('What is this?')
    expect(names(0)).toEqual(['slow.png'])
  })

  it('name a file that is no picture, and stop at twenty', async () => {
    await paste('bad.pdf', 'a.png')
    expect(notice()).toContain('bad.pdf')
    expect(thumbs()).toHaveLength(1)
    await paste(...Array.from({ length: 20 }, (_, i) => `${i}.png`))
    expect(thumbs()).toHaveLength(20)
    expect(notice()).toContain('20')
  })
})

describe('the add menu of the message box', () => {
  const press = async (label: string) => {
    const button = [...document.querySelectorAll('button')].find(
      (one) => one.getAttribute('aria-label') === label || one.textContent === label,
    )!
    await act(async () => button.click())
    await settle()
  }

  it('adds pictures picked from a file', async () => {
    const picker = host.querySelector<HTMLInputElement>('input[type=file]')!
    const opened = vi.spyOn(picker, 'click').mockImplementation(() => {})
    await press('Add')
    await press('Add file')
    expect(opened).toHaveBeenCalledOnce()
    Object.defineProperty(picker, 'files', {
      configurable: true,
      value: [new File(['x'], 'sketch.png', { type: 'image/png' })],
    })
    await act(async () => void picker.dispatchEvent(new Event('change', { bubbles: true })))
    await settle()
    expect(thumbs()).toHaveLength(1)
    await send('Draw this')
    expect(names(0)).toEqual(['sketch.png'])
  })

  it('sends the text of a skill picked there in front of the message it is on', async () => {
    await press('Add')
    await press('Skills')
    await act(async () => document.querySelector<HTMLElement>('.ai-plus-skill')!.click())
    expect(host.querySelectorAll('.ai-composer .ai-skill-chip')).toHaveLength(1)
    await send('A flowchart of sign-up')
    const { user } = sent(0)
    expect(user).toContain('<skill name="brand">\nDraw in brand colours.\n</skill>')
    expect(JSON.parse(user.slice(user.indexOf('{"request"'))).request).toBe(
      'A flowchart of sign-up',
    )
    expect(host.querySelectorAll('.ai-composer .ai-skill-chip')).toHaveLength(0)
    expect(host.querySelectorAll('.ai-msg-user .ai-skill-chip')).toHaveLength(1)
    await send('And of sign-in')
    expect(sent(1).user.startsWith('{"request"')).toBe(true)
  })
})
