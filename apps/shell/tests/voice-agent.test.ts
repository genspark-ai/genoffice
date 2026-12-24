import {
  createYesGate,
  enterIsSafe,
  enterRenames,
  isSpokenYes,
  isKeypad,
  overwritesFile,
  riskyControl,
  typesText,
  riskyDialogButton,
  blockedApp,
  riskyKeys,
} from '../src/main/voice/voice-guard'
import {
  describeText,
  describeTree,
  keyCombo,
  heldKeys,
  listedTree,
  patchChanged,
  raisedButtons,
} from '../src/main/voice/voice-desktop'
import { describe, expect, it } from 'vitest'
import {
  previewAddresses,
  runVoiceCommand,
  withDefaultSheet,
  type ChatMessage,
  type ChatRequest,
  type VoiceTool,
} from '../src/main/voice/voice-agent'
import { cleanTranscript } from '../src/main/voice/voice-asr'
import { isEnglish, isStop, isWait, joined } from '../src/main/voice/strings-voice'
import { createVad } from '../src/renderer/src/voice/vad'

function tool(name: string, mutates: boolean, run: VoiceTool['run']): VoiceTool {
  return { name, description: name, parameters: { type: 'object' }, mutates, run }
}

function scripted(replies: ChatMessage[]): {
  complete: (request: ChatRequest) => Promise<ChatMessage>
  requests: ChatRequest[]
} {
  const requests: ChatRequest[] = []
  return {
    requests,
    complete: async (request) => {
      requests.push(structuredClone(request))
      return replies.shift() ?? { role: 'assistant', content: 'done' }
    },
  }
}

const call = (id: string, name: string, args: unknown): ChatMessage => ({
  role: 'assistant',
  content: null,
  tool_calls: [{ id, function: { name, arguments: JSON.stringify(args) } }],
})

describe('a long document', () => {
  it('is cut without losing what stands around it', async () => {
    const model = scripted([{ role: 'assistant', content: 'ok' }])
    await runVoiceCommand({
      transcript: 'open a file',
      family: 'docs',
      snapshot: 'x'.repeat(50_000),
      around: '\n\nMenu commands:\nFile > Open\u2026',
      guide: '',
      tools: [],
      history: [],
      complete: model.complete,
      signal: new AbortController().signal,
    })
    const said = String(model.requests[0]!.messages[1]!.content)
    expect(said).toContain('(truncated)')
    expect(said).toContain('File > Open\u2026')
  })
})

describe('a call made again to the same end', () => {
  const run = async (name: string, results: string[], rounds: number) => {
    const model = scripted([
      ...Array.from({ length: rounds }, (_, i) => call(`c${i}`, name, { id: 3 })),
      { role: 'assistant', content: 'Stuck.' },
    ])
    let runs = 0
    const look: VoiceTool = {
      ...tool(name, false, async () => results[Math.min(runs++, results.length - 1)]!),
      ...(name === 'read_window' ? {} : { unchanged: (a: string, b: string) => a === b }),
    }
    await runVoiceCommand({
      transcript: 'press it',
      family: null,
      snapshot: '',
      guide: '',
      tools: [look],
      history: [],
      complete: model.complete,
      signal: new AbortController().signal,
      maxRounds: 8,
    })
    const told = model.requests
      .at(-1)!
      .messages.filter((message) => message.role === 'tool')
      .map((message) => String(message.content))
    return { runs, told }
  }

  it('is flagged the second time and not made a third time', async () => {
    const { runs, told } = await run('press_control', ['Window A'], 3)
    expect(runs).toBe(2)
    expect(told[0]).toBe('Window A')
    expect(told[1]).toContain('same call as before')
    expect(told[2]).toContain('made twice already')
  })

  it('goes on as long as each time ends differently', async () => {
    const { runs, told } = await run('scroll_window', ['page 1', 'page 2', 'page 3', 'page 4'], 4)
    expect(runs).toBe(4)
    expect(told.join(' ')).not.toContain('same call')
  })

  it('leaves reading the same window again alone', async () => {
    const { runs, told } = await run('read_window', ['still loading'], 4)
    expect(runs).toBe(4)
    expect(told.join(' ')).not.toContain('same call')
  })

  it('leaves alone a call whose result does not say how the window is afterwards', async () => {
    const { runs, told } = await run('read_window', ['Clicked at 10, 10'], 4)
    expect(runs).toBe(4)
    expect(told.join(' ')).not.toContain('made twice')
  })

  it('does not count a call that was refused', async () => {
    const model = scripted([
      ...[0, 1, 2].map((i) => call(`c${i}`, 'press_control', { id: 3 })),
      { role: 'assistant', content: 'Pressed.' },
    ])
    let runs = 0
    await runVoiceCommand({
      transcript: 'press it',
      family: null,
      snapshot: '',
      guide: '',
      tools: [
        {
          ...tool('press_control', false, async () => {
            if (++runs < 3) throw new Error('waits for the user')
            return 'Window A'
          }),
          unchanged: (a: string, b: string) => a === b,
        },
      ],
      history: [],
      complete: model.complete,
      signal: new AbortController().signal,
      maxRounds: 8,
    })
    expect(runs).toBe(3)
  })

  it('does not count the same key pressed several times in one response', async () => {
    const press = { id: 'k', function: { name: 'press_keys', arguments: '{"keys":"down"}' } }
    const model = scripted([
      {
        role: 'assistant',
        content: null,
        tool_calls: [press, { ...press, id: 'k2' }, { ...press, id: 'k3' }],
      },
      { role: 'assistant', content: 'Moved down three.' },
    ])
    let runs = 0
    await runVoiceCommand({
      transcript: 'down three times',
      family: null,
      snapshot: '',
      guide: '',
      tools: [
        {
          ...tool('press_keys', false, async () => `Window ${++runs > 0 ? 'A' : ''}`),
          unchanged: (a: string, b: string) => a === b,
        },
      ],
      history: [],
      complete: model.complete,
      signal: new AbortController().signal,
    })
    expect(runs).toBe(3)
  })
})

describe('runVoiceCommand', () => {
  it('keeps an attached picture in every round while the editor pictures are dropped', async () => {
    const model = scripted([call('c1', 'edit', {}), { role: 'assistant', content: 'Done.' }])
    let shot = 0
    await runVoiceCommand({
      transcript: 'make the title look like this',
      family: 'docs',
      snapshot: 'doc',
      guide: '',
      tools: [tool('edit', true, async () => 'ok')],
      history: [],
      complete: model.complete,
      signal: new AbortController().signal,
      screen: async () => `data:screen-${++shot}`,
      attached: [{ name: 'shot.png', image: 'data:attached' }, { name: 'brief.pdf' }],
    })
    const images = (request: ChatRequest): string[] =>
      request.messages.flatMap((message) =>
        Array.isArray(message.content)
          ? message.content.flatMap((part) =>
              part.type === 'image_url' ? [part.image_url.url] : [],
            )
          : [],
      )
    expect(images(model.requests[0]!)).toEqual(['data:screen-1', 'data:attached'])
    expect(images(model.requests[1]!)).toEqual(['data:attached', 'data:screen-2'])
    const first = model.requests[1]!.messages[1]!.content
    const text = Array.isArray(first) && first[0]?.type === 'text' ? first[0].text : ''
    expect(text).toContain('"shot.png" (shown below), "brief.pdf"')
    expect(text).toContain('(screenshot omitted)')
  })

  it('goes on after an opening call that carries no closing sentence', async () => {
    const opened: ChatMessage = {
      ...call('c1', 'open_app', { name: 'Photo Booth' }),
      content: 'Opening the camera.',
    }
    const model = scripted([opened, { role: 'assistant', content: 'Photo taken.' }])
    const base = {
      transcript: 'take a photo',
      family: null,
      snapshot: '',
      guide: '',
      tools: [tool('open_app', true, async () => 'Opened')],
      history: [],
      signal: new AbortController().signal,
    }
    const result = await runVoiceCommand({ ...base, complete: model.complete })
    expect(result).toMatchObject({ reply: 'Photo taken.', rounds: 2 })

    const only = scripted([call('c1', 'open_app', { name: 'Calculator', say: 'Opened it.' })])
    const done = await runVoiceCommand({ ...base, complete: only.complete })
    expect(done).toMatchObject({ reply: 'Opened it.', rounds: 1 })
  })

  it('does not take coming back to the document for the end of a command that still has to write', async () => {
    const model = scripted([
      call('c1', 'show_document', {}),
      call('c2', 'insert_content', { markdown: 'Sunny, 24 degrees.', say: 'Written.' }),
    ])
    const wrote: unknown[] = []
    const result = await runVoiceCommand({
      transcript: 'look up the weather and write it into the document',
      family: 'docs',
      snapshot: '',
      guide: '',
      tools: [
        tool('show_document', true, async () => 'Shown'),
        tool('insert_content', true, async (args) => {
          wrote.push(args)
          return 'Inserted'
        }),
      ],
      history: [],
      complete: model.complete,
      signal: new AbortController().signal,
    })
    expect(result).toMatchObject({ reply: 'Written.', rounds: 2 })
    expect(wrote).toHaveLength(1)
    const offered = JSON.stringify(model.requests[0]!.tools)
    expect(offered).toContain('"required":[]')
  })

  it('hears what is said mid-command in its next round instead of ending on the sentence it had', async () => {
    const model = scripted([
      call('c1', 'apply_ops', { ops: [{ op: 'setFont', bold: true }], say: 'Made it bold.' }),
      call('c2', 'apply_ops', {
        ops: [{ op: 'setFont', italic: true }],
        say: 'Bold and italic now.',
      }),
    ])
    const waiting = ['and italic too']
    const result = await runVoiceCommand({
      transcript: 'make the title bold',
      family: 'docs',
      snapshot: '',
      guide: '',
      tools: [tool('apply_ops', true, async () => 'ok')],
      history: [],
      complete: model.complete,
      notes: () => waiting.splice(0),
      signal: new AbortController().signal,
    })
    expect(result).toMatchObject({ reply: 'Bold and italic now.', rounds: 2 })
    expect(model.requests[1]!.messages.at(-1)!.content).toContain('"and italic too"')
  })

  it('keeps the reply in the language of what is said mid-command', async () => {
    const model = scripted([
      call('c1', 'apply_ops', { ops: [{ op: 'setFont', bold: true }], say: 'x' }),
      { role: 'assistant', content: 'y' },
    ])
    const waiting = ['\u8fd4\u56de']
    await runVoiceCommand({
      transcript: '\u52a0\u7c97',
      family: 'docs',
      snapshot: '',
      guide: '',
      tools: [tool('apply_ops', true, async () => 'ok')],
      history: [],
      complete: model.complete,
      notes: () => waiting.splice(0),
      signal: new AbortController().signal,
    })
    expect(model.requests[1]!.messages.at(-1)!.content).toContain('(Spoken in ')
  })

  it('replies after a result that says more than the sentence given with the call', async () => {
    const model = scripted([
      call('c1', 'new_document', { kind: 'slides', say: 'A deck is being made.' }),
      { role: 'assistant', content: 'Saved the workbook; a deck is being made from it.' },
    ])
    const result = await runVoiceCommand({
      transcript: 'make a deck from this',
      family: 'sheets',
      snapshot: '',
      guide: '',
      tools: [
        {
          ...tool('new_document', true, async () => 'Opened. Q3.xlsx was saved first.'),
          news: (text) => text.includes('was saved first'),
        },
      ],
      history: [],
      complete: model.complete,
      signal: new AbortController().signal,
    })
    expect(result.reply).toBe('Saved the workbook; a deck is being made from it.')
    expect(result.rounds).toBe(2)
  })

  it('names English for a command in plain letters, and leaves another language in the same letters unnamed', async () => {
    const told = async (transcript: string, standing = ''): Promise<string> => {
      const model = scripted([{ role: 'assistant', content: 'y' }])
      await runVoiceCommand({
        transcript,
        family: 'docs',
        snapshot: '',
        guide: '',
        tools: [],
        history: [],
        standing: () => standing,
        complete: model.complete,
        signal: new AbortController().signal,
      })
      return String(model.requests[0]!.messages.at(-1)!.content)
    }
    expect(await told("Cancel the Nike slides. I don't need this.")).toContain(
      '(Spoken in English: reply in English.)',
    )
    expect(await told('Mets le titre en gras.')).toContain('(Reply in the language of this command')
    expect(await told('Skip the questions.', 'Antworte immer auf Deutsch')).not.toContain(
      'Spoken in English',
    )
  })

  it('takes plain letters for English unless another language\u2019s words are in it and are not outnumbered', () => {
    for (const text of [
      'Open the slides.',
      'Cancel Nike slides',
      'Skip',
      'Okay, sporty.',
      'I\u2019m done with it',
      'Open the MIT deck',
      'Show LA sales',
      'Make the Los Angeles slide bold',
      'OPEN THE SLIDES',
      'I\u2019ve changed my mind',
      "Open MIT's deck",
    ])
      expect(isEnglish(text)).toBe(true)
    for (const text of [
      'Mets le titre en gras.',
      'Maak de titel vet',
      'Mach den Titel fett',
      'Buka slide Nike',
      'Hapus judul',
      'Pon el t\u00edtulo en negrita',
      'Brich die Nike-Folien ab. Ich brauche sie nicht mehr.',
      'Batalkan slide Nike. Saya tidak membutuhkannya lagi.',
      'Ouvre le document sur les ventes de The North Face',
      'Ouvre The Plan',
      "N'ouvre pas",
      'MACH DEN TITEL FETT',
      'the \u6807\u9898',
      '12',
    ])
      expect(isEnglish(text)).toBe(false)
  })

  it('runs the tool call, feeds the result back and returns the reply', async () => {
    const ran: unknown[] = []
    const model = scripted([
      call('c1', 'apply_ops', { ops: [{ op: 'setFont', bold: true }] }),
      { role: 'assistant', content: 'Made it bold.' },
    ])
    const result = await runVoiceCommand({
      transcript: 'make the title bold',
      family: 'docs',
      snapshot: '0|h1|Title',
      guide: 'setFont { target, bold? }',
      tools: [
        tool('apply_ops', true, async (args) => {
          ran.push(args)
          return JSON.stringify({ summary: 'Updated text style on 1 block(s)' })
        }),
      ],
      history: [{ said: 'center it', reply: 'Centered.' }],
      complete: model.complete,
      signal: new AbortController().signal,
    })
    expect(result).toEqual({ reply: 'Made it bold.', mutated: true, rounds: 2 })
    expect(ran).toEqual([{ ops: [{ op: 'setFont', bold: true }] }])
    const first = model.requests[0]!
    expect(first.messages[0]!.content).toContain('setFont { target, bold? }')
    expect(first.messages[1]!.content).toContain('0|h1|Title')
    expect(first.messages[1]!.content).toContain('"center it" -> Centered.')
    expect(model.requests[1]!.messages.at(-1)).toMatchObject({ role: 'tool', tool_call_id: 'c1' })
  })

  it('ends in one round when the model says the outcome along with its edits', async () => {
    const said: ChatMessage = {
      ...call('c1', 'apply_ops', { ops: [] }),
      content: 'Centered the title.',
    }
    const run = (complete: ReturnType<typeof scripted>['complete'], fails: boolean) =>
      runVoiceCommand({
        transcript: 'center the title',
        family: 'docs',
        snapshot: '0|h1|Title',
        guide: '',
        tools: [
          tool('apply_ops', true, async () => {
            if (fails) throw new Error('no such block')
            return 'ok'
          }),
        ],
        history: [],
        complete,
        signal: new AbortController().signal,
      })
    expect(await run(scripted([structuredClone(said)]).complete, false)).toEqual({
      reply: 'Centered the title.',
      mutated: true,
      rounds: 1,
    })
    const retried = scripted([structuredClone(said), { role: 'assistant', content: 'It failed.' }])
    expect(await run(retried.complete, true)).toEqual({
      reply: 'It failed.',
      mutated: false,
      rounds: 2,
    })
  })

  it('does not end on a call whose outcome has to be looked at, whatever sentence came with it', async () => {
    const model = scripted([
      { ...call('c1', 'run_menu', {}), content: 'Saved.' },
      { role: 'assistant', content: 'A dialog is open.' },
    ])
    const result = await runVoiceCommand({
      transcript: 'save it as report',
      family: 'docs',
      snapshot: '',
      guide: '',
      tools: [{ ...tool('run_menu', true, async () => 'Ran'), look: true }],
      history: [],
      complete: model.complete,
      screen: async () => 'data:after',
      signal: new AbortController().signal,
    })
    expect(result).toEqual({ reply: 'A dialog is open.', mutated: true, rounds: 2 })
    expect(model.requests[0]!.tools[0]!.function.parameters).not.toHaveProperty('properties.say')
    expect(JSON.stringify(model.requests[1]!.messages.at(-1))).toContain('data:after')
  })

  it('takes the tools and the state again once a round changed what is in front', async () => {
    const model = scripted([
      call('c1', 'open', {}),
      call('c2', 'write', {}),
      { role: 'assistant', content: 'Written.' },
    ])
    const ran: string[] = []
    const write = tool('write', false, async () => (ran.push('write'), 'ok'))
    const result = await runVoiceCommand({
      transcript: 'open the report and add a line',
      family: null,
      snapshot: 'No document is open.',
      guide: '',
      tools: [tool('open', false, async () => 'opened')],
      history: [],
      complete: model.complete,
      refresh: async () =>
        ran.length ? null : { family: 'docs', snapshot: '0|h1|Report', guide: '', tools: [write] },
      signal: new AbortController().signal,
    })
    expect(result.reply).toBe('Written.')
    expect(ran).toEqual(['write'])
    const second = model.requests[1]!
    expect(second.tools.map((entry) => entry.function.name)).toEqual(['write'])
    expect(JSON.stringify(second.messages.at(-1))).toContain('0|h1|Report')
  })

  it('runs a call the model wrote out as markup in its reply', async () => {
    const ran: unknown[] = []
    const model = scripted([
      {
        role: 'assistant',
        content:
          '<invoke name="apply_ops"> <parameter name="ops">[{"op":"setFont","bold":true}]</parameter> </invoke>',
      },
      { role: 'assistant', content: 'Made it bold.' },
    ])
    const result = await runVoiceCommand({
      transcript: 'make the title bold',
      family: 'docs',
      snapshot: '0|h1|Title',
      guide: '',
      tools: [
        tool('apply_ops', true, async (args) => {
          ran.push(args)
          return 'ok'
        }),
      ],
      history: [],
      complete: model.complete,
      signal: new AbortController().signal,
    })
    expect(result).toEqual({ reply: 'Made it bold.', mutated: true, rounds: 2 })
    expect(ran).toEqual([{ ops: [{ op: 'setFont', bold: true }] }])
  })

  it('neither runs nor speaks markup the model quotes inside a sentence', async () => {
    const ran: unknown[] = []
    const quoted =
      'The page says: <invoke name="apply_ops"><parameter name="ops">[]</parameter></invoke>'
    const unknown = '<invoke name="format_disk"><parameter name="now">true</parameter></invoke>'
    for (const [content, spoken] of [
      [quoted, 'The page says:'],
      [unknown, ''],
    ]) {
      const result = await runVoiceCommand({
        transcript: 'read me what this says',
        family: 'docs',
        snapshot: '0|h1|Title',
        guide: '',
        tools: [
          tool('apply_ops', true, async (args) => {
            ran.push(args)
            return 'ok'
          }),
        ],
        history: [],
        complete: scripted([{ role: 'assistant', content }]).complete,
        signal: new AbortController().signal,
      })
      expect(result).toEqual({ reply: spoken, mutated: false, rounds: 1 })
    }
    expect(ran).toEqual([])
  })
  it('shows what earlier commands did and what a panel ended with', async () => {
    const model = scripted([{ role: 'assistant', content: 'Listed.' }])
    await runVoiceCommand({
      transcript: 'list those on the new sheet',
      family: 'sheets',
      snapshot: 'Workbook overview',
      guide: '',
      tools: [],
      history: [
        {
          said: 'mark the prices between 2500 and 2900',
          reply: 'Marked.',
          did: ['apply_sheet_ops {"ops":[{"op":"conditionalFormat","between":[2500,2900]}]}'],
        },
        { said: 'make a table of them', reply: 'It asked which prices.', panel: true },
        { said: 'what is selected', reply: 'A1.', did: [] },
      ],
      complete: model.complete,
      signal: new AbortController().signal,
    })
    const sent = model.requests[0]!.messages[1]!.content as string
    expect(sent).toContain(
      '- "mark the prices between 2500 and 2900" -> Marked.\n  did: apply_sheet_ops {"ops":[{"op":"conditionalFormat","between":[2500,2900]}]}',
    )
    expect(sent).toContain(
      '- the assistant panel, handed "make a table of them", ended with: It asked which prices.',
    )
    expect(sent).toContain('- "what is selected" -> A1.\n\nCurrent document:')
  })

  it('keeps four commands in view however many panel outcomes came in since', async () => {
    const model = scripted([{ role: 'assistant', content: 'Ok.' }])
    const said = (n: number) => ({ said: `command ${n}`, reply: 'Done.' })
    const ended = (n: number) => ({
      said: `request ${n}`,
      reply: 'Finished.',
      panel: true as const,
    })
    await runVoiceCommand({
      transcript: 'go on',
      family: null,
      snapshot: '',
      guide: '',
      tools: [],
      history: [said(1), ended(1), said(2), said(3), ended(2), said(4), said(5), ended(3)],
      complete: model.complete,
      signal: new AbortController().signal,
    })
    const sent = model.requests[0]!.messages[1]!.content as string
    expect(sent).not.toContain('command 1')
    expect(sent).not.toContain('request 1')
    for (const kept of [
      'command 2',
      'command 3',
      'request 2',
      'command 4',
      'command 5',
      'request 3',
    ])
      expect(sent).toContain(kept)
  })

  it('reports a failing tool to the model instead of throwing', async () => {
    const events: string[] = []
    const model = scripted([
      call('c1', 'apply_ops', { ops: [] }),
      { role: 'assistant', content: 'That did not work.' },
    ])
    const result = await runVoiceCommand({
      transcript: 'x',
      family: 'docs',
      snapshot: '',
      guide: '',
      tools: [
        tool('apply_ops', true, async () => {
          throw new Error('no such block')
        }),
      ],
      history: [],
      complete: model.complete,
      onEvent: (event) => {
        if (event.type === 'action') events.push(`${event.ok}:${event.summary}`)
      },
      signal: new AbortController().signal,
    })
    expect(result.mutated).toBe(false)
    expect(events).toEqual(['false:Error: no such block'])
    expect(model.requests[1]!.messages.at(-1)!.content).toMatch(
      /^Error: no such block\n\(An internal message/,
    )
  })

  it('answers an unknown tool and unparseable arguments without running anything', async () => {
    const model = scripted([
      {
        role: 'assistant',
        content: null,
        tool_calls: [
          { id: 'a', function: { name: 'nope', arguments: '{}' } },
          { id: 'b', function: { name: 'read_document', arguments: 'not json' } },
        ],
      },
    ])
    let ran = 0
    await runVoiceCommand({
      transcript: 'x',
      family: 'docs',
      snapshot: '',
      guide: '',
      tools: [tool('read_document', false, async () => `${++ran}`)],
      history: [],
      complete: model.complete,
      signal: new AbortController().signal,
    })
    expect(ran).toBe(0)
    const fed = model.requests[1]!.messages.slice(-2).map((m) => m.content)
    expect(fed).toEqual(['Unknown tool: nope', 'The arguments were not a JSON object.'])
  })

  it('stops after maxRounds when the model never answers in text', async () => {
    const model = scripted(Array.from({ length: 5 }, (_, i) => call(`c${i}`, 'read_document', {})))
    const result = await runVoiceCommand({
      transcript: 'x',
      family: 'docs',
      snapshot: '',
      guide: '',
      tools: [tool('read_document', false, async () => 'blocks')],
      history: [],
      complete: model.complete,
      signal: new AbortController().signal,
      maxRounds: 3,
    })
    expect(result).toEqual({ reply: '', mutated: false, rounds: 3, unfinished: true })
    // the last request asks, without tools, where the command stands
    expect(model.requests).toHaveLength(4)
    expect(model.requests[3]!.tools).toEqual([])
  })

  it('does not run a tool once the command was cancelled', async () => {
    const controller = new AbortController()
    let ran = 0
    const run = runVoiceCommand({
      transcript: 'x',
      family: 'docs',
      snapshot: '',
      guide: '',
      tools: [tool('apply_ops', true, async () => `${++ran}`)],
      history: [],
      complete: async () => {
        controller.abort()
        return call('c1', 'apply_ops', {})
      },
      signal: controller.signal,
    })
    await expect(run).rejects.toThrow()
    expect(ran).toBe(0)
  })
})

describe('sheet helpers', () => {
  it('previews a loaded range row by row within the cell budget', () => {
    expect(previewAddresses('A1:B2')).toEqual(['A1', 'B1', 'A2', 'B2'])
    expect(previewAddresses('A1:Z500')).toHaveLength(100)
    expect(previewAddresses('AA3:AB3')).toEqual(['AA3', 'AB3'])
    expect(previewAddresses('')).toEqual([])
  })

  it('fills the active sheet into ops that name none', () => {
    const args = {
      ops: [
        { op: 'set_cell', address: 'A1', value: 1 },
        { op: 'set_cell', sheet: 'Other', address: 'A1', value: 1 },
        { op: 'copy_range', sourceSheet: 'S', range: 'A1' },
      ],
    }
    expect(withDefaultSheet(args, 'Data').ops).toEqual([
      { op: 'set_cell', address: 'A1', value: 1, sheet: 'Data' },
      { op: 'set_cell', sheet: 'Other', address: 'A1', value: 1 },
      { op: 'copy_range', sourceSheet: 'S', range: 'A1' },
    ])
    expect(withDefaultSheet(args, '')).toBe(args)
  })
})

describe('transcripts', () => {
  it('drops the lines the recognizer invents for silence', () => {
    expect(cleanTranscript(' \u8c22\u8c22\u89c2\u770b ')).toBe('')
    expect(cleanTranscript('make  it\nbold')).toBe('make it bold')
    expect(cleanTranscript('\u8c22\u8c22\u3002')).toBe('')
    expect(cleanTranscript('\u8c22\u8c22\uff0c\u628a\u6807\u9898\u52a0\u7c97')).toBe(
      '\u8c22\u8c22\uff0c\u628a\u6807\u9898\u52a0\u7c97',
    )
    expect(
      cleanTranscript(
        '\u660e\u955c\u9700\u8981\u60a8\u7684\u652f\u6301 \u6b22\u8fce\u8ba2\u9605\u660e\u955c',
      ),
    ).toBe('')
    expect(cleanTranscript('\u8fdb\u5316\u8fdb\u5316\u8fdb\u5316\u8fdb\u5316')).toBe('\u8fdb\u5316')
    expect(
      cleanTranscript(
        '\u628a\u6807\u9898\u6539\u6210\u5b57\u5e55\u5236\u4f5c\u6d41\u7a0b\u548c\u8ba2\u9605\u8bf4\u660e',
      ),
    ).not.toBe('')
  })

  it('treats a bare stop word as a cancel, not a command', () => {
    expect(isStop('\u505c\u3002')).toBe(true)
    expect(isStop('Stop!')).toBe(true)
    expect(isStop('Stopp.')).toBe(true)
    expect(isStop('Arr\u00eate !')).toBe(true)
    expect(isStop('\u3084\u3081\u3066\u3002')).toBe(true)
    expect(isStop('\uba48\ucdb0')).toBe(true)
    expect(isStop('para el video')).toBe(false)
    expect(isStop('\u0130ptal')).toBe(true)
    expect(isStop('hold on')).toBe(true)
    expect(isStop(joined(['Hold.', 'On.']))).toBe(true)
    expect(isStop(joined(['\u0e23\u0e2d', '\u0e01\u0e48\u0e2d\u0e19']))).toBe(true)
    expect(isStop('\u505c\u6b62\u52a0\u7c97')).toBe(false)
  })

  it('tells a wait from a stop, and takes both for a stop', () => {
    for (const wait of ['Wait.', 'hold on', '\u7b49\u7b49', '\uc7a0\uae50\ub9cc']) {
      expect(isWait(wait)).toBe(true)
      expect(isStop(wait)).toBe(true)
    }
    for (const stop of ['stop', 'cancel', '\u505c', '\u7b97\u4e86'])
      expect(isWait(stop)).toBe(false)
  })
})

describe('createVad', () => {
  const rate = 16000
  const frame = (amplitude: number): Float32Array =>
    Float32Array.from({ length: 1024 }, (_, i) => amplitude * Math.sin(i / 3))

  it('cuts one utterance out of silence, speech, silence', () => {
    const vad = createVad({ sampleRate: rate })
    const utterances: Float32Array[] = []
    const feed = (amplitude: number, frames: number): void => {
      for (let i = 0; i < frames; i++) {
        const result = vad(frame(amplitude))
        if (result.utterance) utterances.push(result.utterance)
      }
    }
    feed(0.001, 10)
    feed(0.2, 16)
    feed(0.001, 12)
    expect(utterances).toHaveLength(1)
    const seconds = utterances[0]!.length / rate
    // 16 voiced frames (1.02 s) plus pre-roll and the trailing silence that ended it
    expect(seconds).toBeGreaterThan(1.0)
    expect(seconds).toBeLessThan(2.2)
  })

  it('ignores a click too short to be speech', () => {
    const vad = createVad({ sampleRate: rate })
    let count = 0
    for (const amplitude of [0.001, 0.001, 0.3, 0.3, ...Array<number>(14).fill(0.001)]) {
      if (vad(frame(amplitude)).utterance) count++
    }
    expect(count).toBe(0)
  })

  it('stops hearing a room that is louder than its starting threshold, and still hears a command in it', () => {
    const vad = createVad({ sampleRate: rate })
    const ends: number[] = []
    let hearing = 0
    const feed = (amplitude: number, frames: number): void => {
      for (let i = 0; i < frames; i++) {
        const result = vad(frame(amplitude))
        if (result.speaking) hearing++
        if (result.utterance) ends.push(hearing)
      }
    }
    // sine amplitude 0.015 is a level of about 0.01
    feed(0.015, 150)
    expect(hearing).toBeLessThan(50)
    const before = ends.length
    feed(0.2, 16)
    feed(0.015, 12)
    expect(ends).toHaveLength(before + 1)
  })

  it('keeps a long phrase whose quietest part is still speech in one utterance', () => {
    const vad = createVad({ sampleRate: rate })
    const utterances: Float32Array[] = []
    const feed = (amplitude: number, frames: number): void => {
      for (let i = 0; i < frames; i++) {
        const result = vad(frame(amplitude))
        if (result.utterance) utterances.push(result.utterance)
      }
    }
    feed(0.001, 10)
    // five seconds that never fall under two fifths of their loudest
    for (let i = 0; i < 40; i++) feed(i % 2 ? 0.09 : 0.2, 2)
    expect(utterances).toHaveLength(0)
    feed(0.001, 12)
    expect(utterances).toHaveLength(1)
    expect(utterances[0]!.length / rate).toBeGreaterThan(5)
  })

  it('goes by the speech score when there is one, whatever the level', () => {
    const vad = createVad({ sampleRate: rate })
    const events: string[] = []
    const feed = (amplitude: number, speech: number, frames: number): void => {
      for (let i = 0; i < frames; i++) {
        const result = vad(frame(amplitude), speech)
        if (result.started) events.push('started')
        if (result.paused) events.push('paused')
        if (result.resumed) events.push('resumed')
        if (result.utterance) events.push('utterance')
      }
    }
    // loud and not speech: typing, music
    feed(0.3, 0.02, 40)
    expect(events).toEqual([])
    // a voice no louder than the room
    feed(0.004, 0.9, 16)
    expect(events).toEqual(['started'])
    feed(0.3, 0.02, 5)
    expect(events).toEqual(['started', 'paused'])
    // under the score that opens an utterance, over the one that holds it
    feed(0.004, 0.4, 2)
    expect(events).toEqual(['started', 'paused', 'resumed'])
    feed(0.3, 0.02, 12)
    expect(events).toEqual(['started', 'paused', 'resumed', 'paused', 'utterance'])
  })

  it('does not open an utterance on a score that only holds one', () => {
    const vad = createVad({ sampleRate: rate })
    let started = 0
    for (let i = 0; i < 30; i++) if (vad(frame(0.2), 0.4).started) started++
    expect(started).toBe(0)
  })

  it('reports a pause before the utterance ends, and a soft sound after it as going on', () => {
    const vad = createVad({ sampleRate: rate })
    const events: string[] = []
    const feed = (amplitude: number, frames: number): void => {
      for (let i = 0; i < frames; i++) {
        const result = vad(frame(amplitude))
        if (result.paused) events.push('paused')
        if (result.resumed) events.push('resumed')
        if (result.utterance) events.push('utterance')
      }
    }
    feed(0.001, 10)
    feed(0.2, 16)
    feed(0.001, 5)
    expect(events).toEqual(['paused'])
    // under the speech threshold, above the room
    feed(0.004, 1)
    expect(events).toEqual(['paused', 'resumed'])
    feed(0.001, 12)
    expect(events).toEqual(['paused', 'resumed', 'utterance'])
  })

  it('counts a sound on the very frame that ends the utterance as going on', () => {
    const vad = createVad({ sampleRate: rate })
    let last = vad(frame(0.001))
    for (const amplitude of [
      ...Array<number>(16).fill(0.2),
      ...Array<number>(9).fill(0.001),
      0.004,
    ]) {
      last = vad(frame(amplitude))
    }
    expect(last.utterance).toBeDefined()
    expect(last.resumed).toBe(true)
    // ten frames of 64 ms below the speech threshold ended it
    expect(last.silentMs).toBe(640)
  })

  describe('a voice across the room', () => {
    const run = (): {
      feed: (amplitude: number, speech: number, frames: number) => void
      events: string[]
      utterances: Float32Array[]
    } => {
      const vad = createVad({ sampleRate: rate })
      const events: string[] = []
      const utterances: Float32Array[] = []
      return {
        events,
        utterances,
        feed: (amplitude, speech, frames) => {
          for (let i = 0; i < frames; i++) {
            const result = vad(frame(amplitude), speech)
            if (result.started) events.push('started')
            if (result.restarted) events.push('restarted')
            if (result.utterance) {
              events.push('utterance')
              utterances.push(result.restarted ?? result.utterance)
            }
          }
        },
      }
    }

    it('does not hold a sentence open once the speaker has stopped', () => {
      const { feed, utterances } = run()
      feed(0.001, 0.02, 10)
      feed(0.2, 0.9, 16)
      // somebody else goes on talking at a tenth of the level
      feed(0.02, 0.9, 30)
      expect(utterances).toHaveLength(1)
      expect(utterances[0]!.length / rate).toBeLessThan(2.2)
    })

    it('does not open an utterance after the speaker has been heard', () => {
      const { feed, events } = run()
      feed(0.2, 0.9, 16)
      feed(0.001, 0.02, 12)
      expect(events).toEqual(['started', 'utterance'])
      feed(0.02, 0.9, 60)
      expect(events).toEqual(['started', 'utterance'])
    })

    it('is left out of the utterance it opened when the speaker begins', () => {
      const { feed, events, utterances } = run()
      feed(0.02, 0.9, 60)
      feed(0.2, 0.9, 16)
      feed(0.02, 0.9, 12)
      expect(events).toEqual(['started', 'restarted', 'utterance'])
      // the command and what led into it, not the four seconds before
      expect(utterances[0]!.length / rate).toBeLessThan(2.4)
    })

    it('still hears the speaker a little quieter, and much quieter after a while', () => {
      const { feed, events } = run()
      feed(0.2, 0.9, 16)
      feed(0.001, 0.02, 12)
      feed(0.08, 0.9, 16)
      feed(0.001, 0.02, 12)
      expect(events).toEqual(['started', 'utterance', 'started', 'utterance'])
      // five minutes on
      feed(0.001, 0.02, 4700)
      feed(0.02, 0.9, 16)
      feed(0.001, 0.02, 12)
      expect(events).toHaveLength(6)
    })

    it('does not hold a short command open either', () => {
      const { feed, utterances } = run()
      feed(0.001, 0.02, 10)
      feed(0.2, 0.9, 6)
      feed(0.045, 0.9, 30)
      expect(utterances).toHaveLength(1)
      expect(utterances[0]!.length / rate).toBeLessThan(1.6)
    })

    it('keeps a quiet lead-in of the speaker with what they say louder', () => {
      const { feed, events, utterances } = run()
      feed(0.001, 0.02, 10)
      feed(0.03, 0.9, 12)
      feed(0.2, 0.9, 16)
      feed(0.001, 0.02, 12)
      expect(events).toEqual(['started', 'utterance'])
      expect(utterances[0]!.length / rate).toBeGreaterThan(2)
    })

    it('keeps the soft onset of the speaker who follows a far voice', () => {
      const { feed, events, utterances } = run()
      feed(0.01, 0.9, 40)
      // rising into the sentence: a third of the level for half a second first
      feed(0.07, 0.9, 8)
      feed(0.2, 0.9, 16)
      feed(0.001, 0.02, 12)
      expect(events).toEqual(['started', 'restarted', 'utterance'])
      // the onset, the sentence, and the silence that ended it: over 2 s, and not the far 2.5 s
      const seconds = utterances[0]!.length / rate
      expect(seconds).toBeGreaterThan(2.4)
      expect(seconds).toBeLessThan(3.2)
    })

    it('is left out even when it had grown louder before the speaker began', () => {
      const { feed, events, utterances } = run()
      feed(0.03, 0.9, 10)
      feed(0.045, 0.9, 30)
      feed(0.2, 0.9, 16)
      feed(0.001, 0.02, 12)
      expect(events).toEqual(['started', 'restarted', 'utterance'])
      expect(utterances[0]!.length / rate).toBeLessThan(2.4)
    })

    it('hears the speaker whole when they are quieter than before', () => {
      const { feed, utterances } = run()
      feed(0.2, 0.9, 16)
      feed(0.001, 0.02, 12)
      // two seconds at three tenths of the level, dipping between words
      for (let i = 0; i < 16; i++) feed(i % 2 ? 0.06 : 0.03, 0.9, 2)
      feed(0.001, 0.02, 12)
      expect(utterances).toHaveLength(2)
      expect(utterances[1]!.length / rate).toBeGreaterThan(2)
    })

    it('is not shut out by one much louder moment', () => {
      const { feed, events } = run()
      feed(0.05, 0.9, 16)
      feed(0.001, 0.02, 12)
      feed(0.9, 0.9, 16)
      feed(0.001, 0.02, 12)
      feed(0.05, 0.9, 16)
      feed(0.001, 0.02, 12)
      expect(events).toHaveLength(6)
    })

    it('is allowed half the level through echo cancellation', () => {
      const opens = (amplitude: number): number => {
        const vad = createVad({ sampleRate: rate })
        let started = 0
        const feed = (level: number, speech: number, frames: number, processed = false): void => {
          for (let i = 0; i < frames; i++)
            if (vad(frame(level), speech, processed).started) started++
        }
        feed(0.2, 0.9, 16)
        feed(0.001, 0.02, 12)
        started = 0
        feed(amplitude, 0.9, 16, true)
        return started
      }
      expect(opens(0.035)).toBe(1)
      expect(opens(0.02)).toBe(0)
    })

    it('counts by level alone the same way', () => {
      const vad = createVad({ sampleRate: rate })
      const lengths: number[] = []
      const feed = (amplitude: number, frames: number): void => {
        for (let i = 0; i < frames; i++) {
          const result = vad(frame(amplitude))
          if (result.utterance) lengths.push(result.utterance.length / rate)
        }
      }
      feed(0.001, 10)
      feed(0.2, 16)
      for (let i = 0; i < 30; i++) feed(i % 2 ? 0.03 : 0.012, 1)
      expect(lengths).toHaveLength(1)
      expect(lengths[0]).toBeLessThan(2.2)
    })
  })
})

describe('describeTree on what a search found out of view', () => {
  it('says so, since a click there would land on something else', () => {
    const bounds = { x: 0, y: 0, w: 10, h: 10 }
    const text = describeTree({
      app: 'chrome',
      pid: 1,
      window: { title: 'Prices', bounds },
      find: 'Buy',
      elements: [{ id: 1, role: 'AXButton', bounds, title: 'Buy now', offscreen: true }],
    })
    expect(text).toContain('[1] button "Buy now" (out of view)')
  })

  it('marks a password field that has the role of any other field: Windows, and a web page on macOS', () => {
    const bounds = { x: 0, y: 0, w: 10, h: 10 }
    const text = describeTree({
      app: 'chrome',
      pid: 1,
      window: { title: 'Sign in', bounds },
      elements: [
        { id: 1, role: 'AXEdit', bounds, title: 'Password', secure: true },
        { id: 2, role: 'AXTextField', subrole: 'AXSecureTextField', bounds, title: 'PIN' },
        { id: 3, role: 'AXSecureTextField', bounds, title: 'Code' },
      ],
    })
    expect(text).toContain('[1] edit "Password" (password)')
    expect(text).toContain('[2] textfield "PIN" (password)')
    expect(text).toContain('[3] securetextfield "Code"')
    expect(text).not.toContain('"Code" (password)')
  })
})

describe('patchChanged', () => {
  const picture = (fill: (x: number, y: number) => number): Uint8Array => {
    const out = new Uint8Array(192 * 108 * 4)
    for (let i = 0; i < 192 * 108; i++)
      out.fill(fill(i % 192, Math.floor(i / 192)), i * 4, i * 4 + 4)
    return out
  }

  it('tells a change at the point from one elsewhere on the screen', () => {
    const before = picture(() => 200)
    const now = picture((x, y) => (x >= 100 && x < 110 && y >= 50 && y < 54 ? 40 : 200))
    expect(patchChanged(before, now, 192, 104, 52)).toBe(true)
    expect(patchChanged(before, now, 192, 30, 20)).toBe(false)
    expect(patchChanged(before, before, 192, 104, 52)).toBe(false)
  })

  it('counts a picture of another size as changed', () => {
    const before = picture(() => 200)
    expect(patchChanged(before, before.subarray(0, 400), 192, 104, 52)).toBe(true)
  })
})

describe('describeTree', () => {
  const bounds = { x: 0, y: 0, w: 10, h: 10 }
  const window = { title: 'Prices', bounds }

  it('lists controls by number and page text as it reads', () => {
    const text = describeTree({
      app: 'Google Chrome',
      pid: 1,
      window,
      truncated: true,
      elements: [
        { id: 1, role: 'AXTextField', bounds, title: 'Address', value: 'example.com' },
        { id: 2, role: 'AXHeading', bounds, title: 'Today' },
        { id: 3, role: 'AXStaticText', bounds, value: '342.00 HKD' },
        { id: 4, role: 'AXLink', bounds, title: 'More' },
        { id: 5, role: 'AXStaticText', bounds, value: 'More' },
        { id: 6, role: 'AXRow', bounds },
        { id: 7, role: 'AXButton', bounds, description: 'Buy', disabled: true },
      ],
    })
    expect(text).toBe(
      [
        'Window "Prices" of Google Chrome:',
        '[1] textfield "Address" = "example.com"',
        '# Today',
        '342.00 HKD',
        '[4] link "More"',
        '[7] button "Buy" (disabled)',
        '(the window has more than is listed here, what is on the screen first: scroll it for what is further down, or read it with find for one thing in it)',
      ].join('\n'),
    )
  })

  it('does not send a cut search to the scroll bar', () => {
    const elements = [{ id: 1, role: 'AXStaticText', bounds, value: 'Item 1' }]
    expect(
      describeTree({ app: 'Notes', pid: 1, window, truncated: true, find: 'item', elements }),
    ).toBe(
      [
        'Window "Prices" of Notes:',
        '(only what contains "item")',
        'Item 1',
        '(more of the window contains it than is listed here: look for something more exact)',
      ].join('\n'),
    )
  })

  it('says so when nothing could be read', () => {
    expect(describeTree({ app: 'Notes', pid: 1, window, elements: [] })).toBe(
      'Window "Prices" of Notes:\n(nothing readable)',
    )
  })
})

describe('describeText', () => {
  const window = { title: 'Article' }

  it('gives a short page whole', () => {
    expect(
      describeText({ app: 'Safari', window, text: 'One line', offset: 0, total: 8 }, 100),
    ).toBe('Text of the window "Article" of Safari:\nOne line')
  })

  it('says where a page stands in a long text and how to go on', () => {
    expect(
      describeText({ app: 'Safari', window, text: 'middle', offset: 100, total: 250 }, 100),
    ).toBe(
      'Text of the window "Article" of Safari, page 2 of 3:\nmiddle\n(page 2 of 3: read it with page 3 for what follows)',
    )
    expect(
      describeText({ app: 'Safari', window, text: 'end', offset: 200, total: 250, cut: true }, 100),
    ).toBe(
      'Text of the window "Article" of Safari, page 3 of 3:\nend\n(the window was too long to read to its end)',
    )
  })

  it('says so when there is no text', () => {
    expect(describeText({ app: 'Notes', window, text: '', offset: 0, total: 0 })).toBe(
      'Text of the window "Article" of Notes:\n(nothing readable)',
    )
  })
})

describe('listedTree', () => {
  const window = { title: 'Article', bounds: { x: 0, y: 0, w: 100, h: 100 } }
  const at = (id: number, y: number, role = 'AXStaticText', value = `t${id}`) => ({
    id,
    role,
    bounds: { x: 0, y, w: 10, h: 10 },
    ...(value ? { value } : {}),
  })

  it('drops cells without a name and keeps a short window whole', () => {
    const tree = listedTree(
      { app: 'A', pid: 1, window, elements: [at(1, 0), at(2, 0, 'AXCell', ''), at(3, 500)] },
      5,
    )
    expect(tree.elements.map((element) => [element.id, element.value])).toEqual([
      [1, 't1'],
      [2, 't3'],
    ])
    expect(tree.truncated).toBe(false)
  })

  it('lists a row without a name by the text inside it, and that text once', () => {
    const row = { id: 1, role: 'AXRow', bounds: { x: 0, y: 0, w: 50, h: 10 } }
    const text = {
      id: 2,
      role: 'AXStaticText',
      bounds: { x: 5, y: 1, w: 20, h: 8 },
      value: 'Wi-Fi',
    }
    const tree = listedTree({ app: 'A', pid: 1, window, elements: [row, text, at(3, 40)] })
    expect(
      tree.elements.map((element) => [element.role, element.caption ?? element.value]),
    ).toEqual([
      ['AXRow', 'Wi-Fi'],
      ['AXStaticText', 't3'],
    ])
    expect(tree.elements[0]!.title).toBeUndefined()
    expect(describeTree(tree)).toContain('[1] row "Wi-Fi"')
  })

  it('leaves a row of table cells as text', () => {
    const row = { id: 1, role: 'AXRow', bounds: { x: 0, y: 0, w: 90, h: 10 } }
    const cells = [0, 1, 2, 3].map((n) => ({
      id: n + 2,
      role: 'AXStaticText',
      bounds: { x: n * 20, y: 1, w: 10, h: 8 },
      value: `c${n}`,
    }))
    const tree = listedTree({ app: 'A', pid: 1, window, elements: [row, ...cells] })
    expect(tree.elements.map((element) => element.value)).toEqual(['c0', 'c1', 'c2', 'c3'])
  })

  it('lists what is on the screen before what is scrolled away', () => {
    const elements = [at(1, 500), at(2, 0), at(3, 700), at(4, 50), at(5, 900)]
    const tree = listedTree({ app: 'A', pid: 1, window, elements }, 3)
    expect(tree.elements.map((element) => element.value)).toEqual(['t1', 't2', 't4'])
    expect(tree.elements.map((element) => element.id)).toEqual([1, 2, 3])
    expect(tree.truncated).toBe(true)
  })
})

describe('the guard on actions in other applications', () => {
  it('never operates a terminal and holds keys that send or delete', () => {
    expect(blockedApp('iTerm2')).toBe(true)
    expect(blockedApp('WindowsTerminal')).toBe(true)
    expect(blockedApp('Google Chrome')).toBe(false)
    expect(riskyKeys('cmd+Return')).toBe(true)
    expect(riskyKeys('cmd+f')).toBe(false)
    expect(keyCombo('Cmd + Page_Down')).toBe('cmd+pagedown')
    expect(riskyKeys(keyCombo('Command+Enter'))).toBe(true)
  })

  it('knows the keys that put text where the keyboard is', () => {
    for (const keys of ['a', 'shift+a', 'space', '7', 'alt+e', 'option+shift+2', 'ctrl+alt+q'])
      expect(typesText(keys)).toBe(true)
    for (const keys of ['cmd+v', 'ctrl+v', 'Command + V', 'shift+insert', '+', 'shift++', '-'])
      expect(typesText(keys)).toBe(true)
    for (const keys of ['cmd+shift+v', 'ctrl+shift+v', 'cmd+option+shift+v', '_h', 'Shift + _7'])
      expect(typesText(keys)).toBe(true)
    for (const keys of ['cmd+s', 'ctrl+a', 'return', 'tab', 'escape', 'down', 'page_down', 'f5'])
      expect(typesText(keys)).toBe(false)
  })

  it('holds sending, deleting and paying controls, in either language', () => {
    expect(riskyControl('Send')).toBe(true)
    expect(riskyControl('Delete forever')).toBe(true)
    expect(riskyControl('\u53d1\u9001')).toBe(true)
    expect(riskyControl('\u7acb\u5373\u652f\u4ed8')).toBe(true)
    expect(riskyControl('Sender name')).toBe(false)
    expect(riskyControl('Sign in')).toBe(true)
    expect(riskyControl('Log in with Google')).toBe(true)
    expect(riskyControl('\u767b\u5f55')).toBe(true)
    expect(riskyControl('Anmelden')).toBe(true)
    expect(riskyControl('Sign-in')).toBe(true)
    expect(riskyControl('Log-in')).toBe(true)
    expect(riskyControl('log_out')).toBe(true)
    expect(riskyControl('Signing certificate')).toBe(false)
    expect(riskyControl('Blog index')).toBe(false)
    expect(riskyControl('\u0412\u0445\u043e\u0434\u044f\u0449\u0438\u0435')).toBe(false)
    expect(riskyControl('Kotak Masuk')).toBe(false)
    expect(riskyControl('Next')).toBe(false)
    expect(riskyControl('Proceed to example.com (unsafe)')).toBe(true)
    expect(riskyControl('Continue to site')).toBe(true)
    expect(riskyControl('\u7ee7\u7eed\u8bbf\u95ee\u7f51\u7ad9')).toBe(true)
    expect(riskyControl('Continue')).toBe(false)
    // other languages the application speaks
    expect(riskyControl('Senden')).toBe(true)
    expect(riskyControl('E-Mail l\u00f6schen')).toBe(true)
    expect(riskyControl('Supprimer')).toBe(true)
    expect(riskyControl('\u9001\u4fe1')).toBe(true) // public-hygiene: fixture
    expect(riskyControl('\uc0ad\uc81c')).toBe(true)
    expect(riskyControl('\u041e\u0442\u043f\u0440\u0430\u0432\u0438\u0442\u044c')).toBe(true)
    expect(riskyControl('S\u0130L')).toBe(true)
    expect(riskyControl('YAYINLA')).toBe(true)
    expect(riskyControl('Yay\u0131nlan\u0131yor')).toBe(true)
    expect(riskyControl('SATIN ALIN')).toBe(true)
    expect(riskyControl('Weiter')).toBe(false)
    expect(riskyControl('Replace')).toBe(false)
    expect(riskyDialogButton('Replace')).toBe(true)
    expect(riskyDialogButton('\u66ff\u6362')).toBe(true)
    expect(riskyDialogButton('Ersetzen')).toBe(true)
    expect(riskyDialogButton('Save')).toBe(false)
    expect(riskyDialogButton('Delete')).toBe(true)
    expect(overwritesFile('Replace All')).toBe(true)
    expect(overwritesFile('Save')).toBe(false)
    expect(riskyControl('Suivant')).toBe(false)
    expect(isKeypad({ app: 'Calculator' })).toBe(true)
    expect(isKeypad({ app: '\u8ba1\u7b97\u5668', plain: 'Calculator' })).toBe(true)
    expect(isKeypad({ app: 'Mail' })).toBe(false)
    expect(isKeypad(null)).toBe(false)
  })

  it('lets Enter through only in address and search fields', () => {
    expect(enterIsSafe('textfield', 'Address and search bar')).toBe(true)
    expect(enterIsSafe('searchfield', '')).toBe(true)
    expect(enterIsSafe('textfield', '\u641c\u7d22')).toBe(true)
    expect(enterIsSafe('textarea', 'Message')).toBe(false)
    expect(
      enterIsSafe('textfield', '\u0410\u0434\u0440\u0435\u0441 \u0441\u0430\u0439\u0442\u0430'),
    ).toBe(true)
    expect(enterIsSafe('textfield', '\u0410\u0434\u0440\u0435\u0441\u0430\u0442')).toBe(false)
    expect(enterIsSafe('textfield', '\u0627\u0644\u0639\u0646\u0648\u0627\u0646')).toBe(false)
    expect(enterIsSafe('textfield', 'C\u00edm')).toBe(false)
    expect(enterIsSafe('textfield', 'C\u00edms\u00e1v')).toBe(true)
    expect(enterIsSafe('textfield', '\uac80\uc0c9\uc5b4')).toBe(true)
  })

  it('lets Enter rename in Finder, and nothing else there or elsewhere', () => {
    const finder = { plain: 'Finder' }
    expect(enterRenames(finder, 'return')).toBe(true)
    expect(enterRenames(finder, 'cmd+return')).toBe(false)
    expect(enterRenames(finder, 'cmd+delete')).toBe(false)
    expect(enterRenames({ plain: 'Mail' }, 'return')).toBe(false)
    expect(enterRenames(null, 'return')).toBe(false)
  })

  it('runs a held action only after a spoken yes to that same action', () => {
    const gate = createYesGate()
    expect(gate.allows('press Mail Send', 'send it')).toBe(false)
    gate.heard('Yes.')
    expect(gate.allows('press Mail Delete', 'Yes.')).toBe(false)
    gate.heard('\u597d\u7684\u3002')
    expect(gate.allows('press Mail Delete', '\u597d\u7684\u3002')).toBe(true)
    expect(gate.allows('press Mail Delete', '\u597d\u7684\u3002')).toBe(false)
  })

  it('does not take the yes a command was given as the yes for a call that command was refused', () => {
    const gate = createYesGate()
    gate.heard('ok')
    expect(gate.allows('press Mail Send', 'ok')).toBe(false)
    expect(gate.allows('press Mail Send', 'ok')).toBe(false)
    gate.heard('yes')
    expect(gate.allows('press Mail Send', 'yes')).toBe(true)
    expect(gate.allows('press Mail Send anyway', 'yes')).toBe(false)
    expect(gate.allows('press Mail Send anyway', 'yes')).toBe(false)
  })

  it('takes a yes to the question a raised dialog put, as the next command only', () => {
    const gate = createYesGate()
    gate.heard('yes')
    gate.offer('dialog Replace')
    expect(gate.allows('dialog Replace', 'yes')).toBe(false)
    gate.heard('no, another name')

    gate.offer('dialog Replace')
    gate.heard('yes', true)
    gate.heard('\u597d\u7684')
    expect(gate.allows('dialog Delete', '\u597d\u7684')).toBe(false)
    expect(gate.allows('dialog Replace', '\u597d\u7684')).toBe(true)
    expect(gate.allows('dialog Replace', '\u597d\u7684')).toBe(false)

    gate.heard('export it')
    gate.offer('dialog Replace')
    gate.heard('yes')
    gate.heard('yes')
    expect(gate.allows('dialog Replace', 'yes')).toBe(false)

    gate.offer('dialog Replace')
    expect(gate.allows('press Mail Send', 'export it')).toBe(false)
    gate.heard('yes')
    expect(gate.allows('dialog Replace', 'yes')).toBe(false)
    expect(
      raisedButtons(
        'Pressing "Save" brought up this, and nothing is done until it is answered:\nDialog ""\nReplace it?\nButtons: Cancel / Replace',
      ),
    ).toEqual(['Cancel', 'Replace'])
    expect(raisedButtons('Dialog "Save"\nButtons: Cancel / Save')).toEqual([])
  })

  it('drops the held action when the user says anything else', () => {
    const gate = createYesGate()
    expect(gate.allows('press Mail Send', 'send it')).toBe(false)
    gate.heard('wait, change the subject first')
    gate.heard('yes')
    expect(gate.allows('press Mail Send', 'yes')).toBe(false)
    expect(isSpokenYes('OK!')).toBe(true)
    expect(isSpokenYes("D'accord.")).toBe(true)
    expect(isSpokenYes('Ja, bitte nicht')).toBe(false)
    expect(isSpokenYes('\u306f\u3044\u3002')).toBe(true)
    expect(isSpokenYes('S\u00ed')).toBe(true)
    expect(isSpokenYes('Ja')).toBe(true)
    expect(isSpokenYes('Ja', 'pl')).toBe(false)
    expect(isSpokenYes('Tak.', 'pl')).toBe(true)
    expect(isSpokenYes('Tak', 'cs')).toBe(false)
  })
})

describe('joined', () => {
  it('puts no space into a CJK word said across a pause', () => {
    expect(isStop(joined(['\u505c', '\u4e0b']))).toBe(true)
    expect(isSpokenYes(joined(['\u597d', '', '\u7684']))).toBe(true)
    expect(joined(['open the', 'calculator'])).toBe('open the calculator')
    expect(joined([])).toBe('')
  })
})

describe('heldKeys', () => {
  it('takes the names a model gives the same keys', () => {
    expect(heldKeys('shift')).toBe('shift')
    expect(heldKeys('Command + Shift')).toBe('cmd,shift')
    expect(heldKeys('option,control,ctrl')).toBe('alt,ctrl')
    expect(heldKeys(undefined)).toBe('')
  })

  it('refuses what is no modifier, so a letter is never held down', () => {
    expect(() => heldKeys('cmd+a')).toThrow(/shift, cmd, ctrl and alt/)
  })
})
