import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import {
  EndsCommand,
  runVoiceCommand,
  type ChatMessage,
  type ChatRequest,
  type VoiceTool,
} from '../src/main/voice/voice-agent'
import { CONFIRM_MS, createConfirmer } from '../src/main/voice/voice-confirm'
import {
  createYesGate,
  keyKinds,
  keyNames,
  riskKinds,
  riskyControl,
  spokenConsent,
  type ConsentTarget,
} from '../src/main/voice/voice-guard'
import type { VoiceConfirm } from '../src/shared/voice-api'

const DELETE: ConsentTarget = { names: ['Delete'], kinds: riskKinds('Delete') }
const KEYS: ConsentTarget = { names: [], kinds: keyKinds('cmd+delete') }
const SEND: ConsentTarget = { names: ['Send'], kinds: riskKinds('Send') }

describe('what a control or a key does', () => {
  it('tells the kinds apart by the words on the control, in any language', () => {
    expect(riskKinds('Delete')).toEqual(['delete'])
    expect(riskKinds('Move to Trash')).toEqual(['delete'])
    expect(riskKinds('\u79fb\u5230\u5e9f\u7eb8\u7bd3')).toEqual(['delete'])
    expect(riskKinds('Send')).toEqual(['send'])
    expect(riskKinds('Pay now')).toEqual(['pay'])
    expect(riskKinds('Replace')).toEqual(['overwrite'])
    expect(riskKinds('Open')).toEqual([])
  })

  it('asks before a press that moves to the bin', () => {
    for (const label of [
      'Move to Trash',
      'Empty Trash',
      '\u79fb\u5230\u5e9f\u7eb8\u7bd3',
      '\u6e05\u7a7a\u56de\u6536\u7ad9',
      'Papierkorb',
    ])
      expect(riskyControl(label)).toBe(true)
    expect(riskyControl('Trashcan Studio')).toBe(false)
  })

  it('takes the keys that delete for a deletion', () => {
    expect(keyKinds('cmd+delete')).toEqual(['delete'])
    expect(keyKinds('Cmd + Backspace')).toEqual(['delete'])
    expect(keyKinds('return')).toEqual([])
  })
})

describe('an answer to the question whether to go ahead', () => {
  it('is a yes, with or without the words said around one', () => {
    for (const said of [
      'yes',
      'Yes, please.',
      'ok do it',
      "I'm sure",
      'I am sure.',
      '\u597d\u7684',
      '\u6211\u786e\u5b9a\u3002',
      '\u597d\u7684\u5427',
      '\u90a3\u5c31\u786e\u5b9a',
    ])
      expect(spokenConsent(said, DELETE), said).toBe(true)
  })

  it('is the action called by its name, in the language of the answer', () => {
    for (const said of [
      'delete',
      'Delete it.',
      'click delete',
      'just delete them',
      '\u5220\u9664\u4ed6\u4eec\u5427\u3002',
      '\u70b9 delete\u3002',
      '\u70b9delete',
      '\u70b9\u51fb\u5220\u9664\u3002',
      '\u70b9\u51fb\u5220\u9664\u5440\u3002',
      '\u628a\u5b83\u4eec\u5220\u6389',
      '\u5e2e\u6211\u5220\u9664',
      '\u6211\u786e\u5b9a\u5220\u9664',
      '\u786e\u5b9a\u5220\u9664',
      '\u597d\u7684\uff0c\u5220\u9664',
    ]) {
      expect(spokenConsent(said, DELETE), said).toBe(true)
      expect(spokenConsent(said, KEYS), said).toBe(true)
    }
  })

  it('is no yes with anything else in it', () => {
    for (const said of [
      "don't delete",
      "I'm not sure",
      "I'm OK",
      'I am okay now',
      'am I sure',
      'do not delete it',
      'delete the other one',
      'delete 26',
      'no',
      'not now',
      'wait',
      '\u4e0d\u8981\u5220\u9664',
      '\u522b\u5220',
      '\u5148\u522b\u5220\u9664',
      '\u4e0d\u597d',
      '\u4e0d\u884c',
      '\u597d\u4e0d\u597d',
      '\u53ef\u4ee5\u5417',
      '\u5220\u9664\u5417',
      '\u5220\u9664\u53e6\u4e00\u4e2a',
      '\u4f60\u4e3a\u4ec0\u4e48\u4e0d\u5220\u9664\u5462\uff1f',
      '\u8fd9\u4e9b\u6587\u4ef6\u80fd\u5220\u6389\u5417\uff1f',
      '\u524a\u9664\u3057\u306a\u3044\u3067',
      '\u0e44\u0e21\u0e48\u0e25\u0e1a',
      'silme',
      'nicht l\u00f6schen',
      '',
      '\u6211',
    ])
      expect(spokenConsent(said, DELETE), said).toBe(false)
  })

  it('is no yes when it is put as a question or asks back', () => {
    for (const said of [
      'delete?',
      'Delete??',
      'sure?',
      'ok?',
      '\u5220\u9664\uff1f',
      '\u786e\u5b9a\uff1f',
      '\u4f60\u786e\u5b9a',
      '\u4f60\u786e\u8ba4\u4e00\u4e0b',
      '\u786e\u8ba4\u4e00\u4e0b',
      '\u5bf9\u5427',
      '\u5220\u9664\u5bf9\u5427',
    ])
      expect(spokenConsent(said, DELETE), said).toBe(false)
  })

  it('is no yes when it is about another button, another thing or somebody else', () => {
    for (const said of [
      'click ok',
      'press confirm',
      'tap yes',
      '\u70b9\u786e\u5b9a',
      'delete all',
      'delete them all',
      'delete those',
      'delete this and that',
      '\u5168\u90e8\u5220\u9664',
      '\u628a\u90a3\u4e9b\u90fd\u5220\u4e86',
      '\u8fd9\u4e2a\u90a3\u4e2a\u90fd\u5220\u6389',
      '\u597d\u5feb',
      '\u7ed9\u6211\u597d\u597d\u8bf4',
      '\u4f60\u884c\u4f60\u70b9',
      '\u4ed6\u8bf4\u53ef\u4ee5',
    ])
      expect(spokenConsent(said, DELETE), said).toBe(false)
  })

  it('takes a yes however the recognizer punctuates it', () => {
    for (const said of ['O.K.', 'Okay!', '\u597d\u7684\uff01', 'go-ahead'])
      expect(spokenConsent(said, DELETE), said).toBe(true)
  })

  it('does not take what is wrong with a site for a go-ahead past its warning', () => {
    const label = 'Proceed to example.com (unsafe)'
    const warning: ConsentTarget = { names: [label], kinds: riskKinds(label) }
    for (const said of ['unsafe', 'this unsafe', '\u4e0d\u5b89\u5168', '\u8fd9\u4e0d\u5b89\u5168'])
      expect(spokenConsent(said, warning), said).toBe(false)
    expect(spokenConsent('yes', warning)).toBe(true)
    expect(spokenConsent('proceed to example.com unsafe', warning)).toBe(true)
  })

  it('takes Enter called by its name for a question about pressing it', () => {
    const enter: ConsentTarget = { names: keyNames('cmd+return'), kinds: keyKinds('cmd+return') }
    for (const said of [
      'press enter',
      'Enter',
      'hit return',
      '\u6309\u56de\u8f66',
      '\u56de\u8f66\u5427',
    ])
      expect(spokenConsent(said, enter), said).toBe(true)
    expect(spokenConsent('send', enter)).toBe(false)
    expect(keyNames('cmd+delete')).toEqual([])
  })

  it('does not take the name of another kind of action for it', () => {
    expect(spokenConsent('send it', DELETE)).toBe(false)
    expect(spokenConsent('\u53d1\u9001\u5427', DELETE)).toBe(false)
    expect(spokenConsent('\u53d1\u5427', DELETE)).toBe(false)
    expect(spokenConsent('\u53d1\u5427', SEND)).toBe(true)
    expect(spokenConsent('delete it', SEND)).toBe(false)
    expect(spokenConsent('\u53d1\u51fa\u53bb\u5427', SEND)).toBe(true)
    expect(spokenConsent('send', SEND)).toBe(true)
  })

  it('takes the words on the button itself, whatever they are', () => {
    const target: ConsentTarget = { names: ['Erase All Content'], kinds: [] }
    expect(spokenConsent('erase all content', target)).toBe(true)
    expect(spokenConsent('erase all', target)).toBe(false)
  })

  it('leaves out a yes that is an everyday word where the application runs', () => {
    expect(spokenConsent('tak', DELETE, 'pl')).toBe(true)
    expect(spokenConsent('tak', DELETE, 'cs')).toBe(false)
  })
})

describe('the yes gate once the question went onto a card', () => {
  it('has nothing waiting when the card is over, so a later yes answers nothing', () => {
    const gate = createYesGate()
    gate.heard('remove these')
    expect(gate.allows('press Finder Delete', 'remove these')).toBe(false)
    gate.drop()
    expect(gate.waiting()).toBeNull()
    gate.heard('yes')
    expect(gate.allows('press Finder Delete', 'yes')).toBe(false)
  })
})

describe('the question put while the call waits', () => {
  beforeEach(() => vi.useFakeTimers())
  afterEach(() => vi.useRealTimers())

  const CARD = { kind: 'press', label: 'Delete', app: 'Finder' } as const
  function asking() {
    const shown: VoiceConfirm[] = []
    const hidden: string[] = []
    const clock = { at: 1000 }
    const confirmer = createConfirmer({
      show: (card) => shown.push(card),
      hide: (id) => hidden.push(id),
      agrees: (said, target) => spokenConsent(said, target),
      now: () => clock.at,
    })
    return { shown, hidden, confirmer, clock }
  }
  const live = (): AbortSignal => new AbortController().signal

  it('shows the card and goes on at its button', async () => {
    const { shown, hidden, confirmer } = asking()
    const answer = confirmer.ask(DELETE, CARD, live())
    expect(shown).toEqual([{ ...CARD, id: '1' }])
    confirmer.press('1', true)
    await expect(answer).resolves.toEqual({ answer: 'yes', by: 'button' })
    expect(hidden).toEqual(['1'])
    expect(confirmer.heard('yes', 2000)).toBeNull()
  })

  it('is a no at the other button, and deaf to the button of an earlier card', async () => {
    const { confirmer } = asking()
    const first = confirmer.ask(DELETE, CARD, live())
    confirmer.press('1', false)
    await expect(first).resolves.toEqual({ answer: 'no', by: 'button' })
    const second = confirmer.ask(DELETE, CARD, live())
    confirmer.press('1', true)
    confirmer.press('2', false)
    await expect(second).resolves.toEqual({ answer: 'no', by: 'button' })
  })

  it('takes a spoken answer that names the action', async () => {
    const { confirmer } = asking()
    const answer = confirmer.ask(DELETE, CARD, live())
    expect(confirmer.heard('\u70b9\u51fb\u5220\u9664\u3002', 1500)).toBe('yes')
    await expect(answer).resolves.toEqual({ answer: 'yes', by: 'said' })
  })

  it('does not take the command said again before the card showed for its answer', async () => {
    const { hidden, confirmer } = asking()
    const answer = confirmer.ask(DELETE, CARD, live())
    expect(confirmer.heard('click delete', 900)).toBe('early')
    expect(hidden).toEqual([])
    expect(confirmer.heard('click delete', 1000)).toBe('yes')
    await expect(answer).resolves.toEqual({ answer: 'yes', by: 'said' })
  })

  it('closes on anything else that is said, which is what the user wants now', async () => {
    const { hidden, confirmer } = asking()
    const answer = confirmer.ask(DELETE, CARD, live())
    expect(confirmer.heard('\u4e0d\u8981\u5220\u9664', 900)).toBe('other')
    await expect(answer).resolves.toEqual({ answer: 'other', by: 'said' })
    expect(hidden).toEqual(['1'])
  })

  it('gives up when nobody answers', async () => {
    const { hidden, confirmer } = asking()
    const answer = confirmer.ask(DELETE, CARD, live())
    vi.advanceTimersByTime(CONFIRM_MS - 1)
    expect(hidden).toEqual([])
    vi.advanceTimersByTime(1)
    await expect(answer).resolves.toEqual({ answer: 'timeout' })
    expect(hidden).toEqual(['1'])
  })

  it('ends with the command that is stopped', async () => {
    const { hidden, confirmer } = asking()
    const stop = new AbortController()
    const answer = confirmer.ask(DELETE, CARD, stop.signal)
    stop.abort(new Error('stopped'))
    await expect(answer).rejects.toThrow('stopped')
    expect(hidden).toEqual(['1'])
    expect(confirmer.heard('yes', 2000)).toBeNull()
    await expect(confirmer.ask(DELETE, CARD, stop.signal)).rejects.toThrow('stopped')
  })
})

describe('a command whose step the user did not let go ahead', () => {
  const call = (id: string, name: string): ChatMessage => ({
    role: 'assistant',
    content: null,
    tool_calls: [{ id, type: 'function', function: { name, arguments: '{}' } }],
  })
  function scripted(replies: ChatMessage[]) {
    const requests: ChatRequest[] = []
    return {
      requests,
      complete: async (request: ChatRequest) => {
        requests.push(structuredClone(request))
        return replies.shift() ?? { role: 'assistant', content: 'done' }
      },
    }
  }
  const tools = (ran: string[]): VoiceTool[] => [
    {
      name: 'press_delete',
      description: 'press',
      parameters: { type: 'object' },
      mutates: true,
      look: true,
      run: async () => {
        ran.push('press_delete')
        throw new EndsCommand('Not done. The user was asked whether to go ahead and chose not to.')
      },
    },
    {
      name: 'press_keys',
      description: 'keys',
      parameters: { type: 'object' },
      mutates: true,
      look: true,
      run: async () => {
        ran.push('press_keys')
        return 'Pressed.'
      },
    },
  ]
  const input = (model: ReturnType<typeof scripted>, ran: string[], notes: string[] = []) => ({
    transcript: 'delete these files',
    family: null,
    snapshot: '',
    guide: '',
    tools: tools(ran),
    history: [],
    complete: model.complete,
    signal: new AbortController().signal,
    notes: () => notes.splice(0),
  })

  it('ends with one sentence and tries nothing in its place', async () => {
    const ran: string[] = []
    const model = scripted([
      {
        role: 'assistant',
        content: null,
        tool_calls: [
          ...call('a', 'press_delete').tool_calls!,
          ...call('b', 'press_keys').tool_calls!,
        ],
      },
      { role: 'assistant', content: 'Nothing was deleted: you did not confirm.' },
      call('c', 'press_keys'),
    ])
    const result = await runVoiceCommand(input(model, ran))
    expect(ran).toEqual(['press_delete'])
    expect(result).toEqual({
      reply: 'Nothing was deleted: you did not confirm.',
      mutated: false,
      rounds: 1,
    })
    expect(model.requests).toHaveLength(2)
    expect(model.requests[1]!.tools).toEqual([])
    const closing = model.requests[1]!.messages.at(-1)!.content as string
    expect(closing).toContain('did not let it go ahead')
    expect(closing).toContain('reply in English')
    const second = model.requests[1]!.messages.find((message) => message.tool_call_id === 'b')
    expect(second?.content).toContain('Not run')
  })

  it('goes on from what the user said meanwhile instead', async () => {
    const ran: string[] = []
    const model = scripted([
      call('a', 'press_delete'),
      { role: 'assistant', content: 'Left as they are.' },
    ])
    const result = await runVoiceCommand(input(model, ran, ['no, keep them']))
    expect(result.reply).toBe('Left as they are.')
    expect(model.requests[1]!.tools).not.toEqual([])
    expect(JSON.stringify(model.requests[1]!.messages)).toContain('no, keep them')
  })
})
