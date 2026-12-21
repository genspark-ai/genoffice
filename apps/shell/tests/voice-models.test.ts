import { afterEach, describe, expect, it, vi } from 'vitest'
import {
  completeOpenAi,
  endpointUrl,
  pcmToWav,
  speechOpenAi,
  spokenPieces,
  createLinkTrial,
  nextSpeechFormat,
  streamSpeechOpenAi,
  toAgentTurns,
  transcribeOpenAi,
} from '../src/main/voice/voice-endpoints'
import { chosenVoiceModels, sanitizeVoiceModels, voiceModelGaps } from '../src/shared/voice-models'

const blank = sanitizeVoiceModels(null)
const account = (signedIn: boolean, mainModel = '', extra = {}) => ({
  signedIn,
  speechSignedIn: signedIn,
  mainModel,
  mainNeedsSignIn: false,
  ...extra,
})

describe('voice model settings', () => {
  it('follows the sign-in until a provider is picked', () => {
    expect(chosenVoiceModels(blank, true)).toEqual({
      asr: 'genspark',
      tts: 'genspark',
      fast: 'genspark',
    })
    expect(chosenVoiceModels(blank, false)).toEqual({ asr: 'custom', tts: 'custom', fast: 'main' })
    const picked = sanitizeVoiceModels({ fast: { provider: 'main' }, asr: { provider: 'custom' } })
    expect(chosenVoiceModels(picked, true)).toEqual({
      asr: 'custom',
      tts: 'genspark',
      fast: 'main',
    })
  })

  it('signed out, the speech blocks must be filled in and the main model carries the commands', () => {
    expect(voiceModelGaps(blank, account(false, 'some-model'))).toEqual({
      asr: 'fields',
      tts: 'fields',
    })
    expect(voiceModelGaps(blank, account(false, ''))).toEqual({
      asr: 'fields',
      tts: 'fields',
      fast: 'main-model',
    })
    expect(voiceModelGaps(blank, account(true, ''))).toEqual({})
  })

  it('a custom endpoint runs without a key, not without a URL or a model', () => {
    const local = sanitizeVoiceModels({
      asr: {
        provider: 'custom',
        custom: { baseUrl: 'http://127.0.0.1:8000/v1/', model: 'whisper' },
      },
      tts: {
        provider: 'custom',
        custom: { baseUrl: 'http://127.0.0.1:8000/v1', voice: ' alloy ' },
      },
    })
    expect(local.asr.custom.baseUrl).toBe('http://127.0.0.1:8000/v1')
    expect(local.tts.custom.voice).toBe('alloy')
    expect(voiceModelGaps(local, account(true, ''))).toEqual({ tts: 'fields' })
  })

  it('Genspark picked while signed out asks for the sign-in', () => {
    const picked = sanitizeVoiceModels({ asr: { provider: 'genspark' } })
    expect(voiceModelGaps(picked, account(false, 'm')).asr).toBe('sign-in')
  })

  it('a lapsed speech sign-in and a signed-out Genspark main model both ask for the sign-in', () => {
    expect(voiceModelGaps(blank, account(true, 'm', { speechSignedIn: false }))).toEqual({
      asr: 'sign-in',
    })
    expect(voiceModelGaps(blank, account(false, '', { mainNeedsSignIn: true })).fast).toBe(
      'sign-in',
    )
  })

  it('drops what is not a setting', () => {
    expect(
      sanitizeVoiceModels({ fast: { provider: 'local', custom: { apiKey: 7 } } }).fast,
    ).toEqual({
      provider: null,
      custom: { baseUrl: '', apiKey: '', model: '' },
    })
    expect(sanitizeVoiceModels({ asr: { provider: 'main' } }).asr.provider).toBeNull()
  })
})

describe('voice endpoints', () => {
  afterEach(() => vi.unstubAllGlobals())

  const endpoint = { baseUrl: 'https://speech.example/v1', apiKey: 'k', model: 'm' }
  const stub = (response: Response) => {
    const fetchMock = vi.fn(async (_url: string, _init: RequestInit) => response)
    vi.stubGlobal('fetch', fetchMock)
    return fetchMock
  }

  it('puts the route before a query string the base URL pins', () => {
    expect(endpointUrl('https://x.example/v1/', '/audio/speech')).toBe(
      'https://x.example/v1/audio/speech',
    )
    expect(
      endpointUrl('https://x.example/openai/?api-version=2026-01-01', '/chat/completions'),
    ).toBe('https://x.example/openai/chat/completions?api-version=2026-01-01')
  })

  it('wraps the recording as a WAV file', () => {
    const wav = pcmToWav(new Uint8Array(320), 16000)
    const view = new DataView(wav.buffer)
    expect(new TextDecoder().decode(wav.slice(0, 4))).toBe('RIFF')
    expect(view.getUint32(24, true)).toBe(16000)
    expect(view.getUint32(40, true)).toBe(320)
    expect(wav.byteLength).toBe(364)
  })

  it('sends the utterance to /audio/transcriptions as a file', async () => {
    const fetchMock = stub(Response.json({ text: ' make it bold ' }))
    const text = await transcribeOpenAi(
      endpoint,
      new Uint8Array(64),
      16000,
      'hint',
      AbortSignal.timeout(1000),
    )
    expect(text).toBe(' make it bold ')
    const [url, init] = fetchMock.mock.calls[0]!
    expect(url).toBe('https://speech.example/v1/audio/transcriptions')
    expect((init.headers as Record<string, string>).Authorization).toBe('Bearer k')
    const form = init.body as FormData
    expect(form.get('model')).toBe('m')
    expect(form.get('prompt')).toBe('hint')
    expect((form.get('file') as File).size).toBe(108)
  })

  it('reports what the endpoint said when it refuses', async () => {
    stub(Response.json({ error: { message: 'no such model' } }, { status: 404 }))
    await expect(
      transcribeOpenAi(endpoint, new Uint8Array(2), 16000, '', AbortSignal.timeout(1000)),
    ).rejects.toThrow('no such model')
  })

  it('asks /audio/speech for an MP3 in the chosen voice, with no key header when there is no key', async () => {
    const fetchMock = stub(new Response(new Uint8Array([1, 2, 3])))
    const audio = await speechOpenAi(
      { ...endpoint, apiKey: '', voice: 'alloy' },
      'Done.',
      AbortSignal.timeout(1000),
    )
    expect(audio.byteLength).toBe(3)
    const [url, init] = fetchMock.mock.calls[0]!
    expect(url).toBe('https://speech.example/v1/audio/speech')
    expect((init.headers as Record<string, string>).Authorization).toBeUndefined()
    expect(JSON.parse(init.body as string)).toEqual({
      model: 'm',
      input: 'Done.',
      voice: 'alloy',
      response_format: 'mp3',
    })
  })

  it('an empty audio reply is a failure', async () => {
    stub(new Response(new Uint8Array(0)))
    await expect(speechOpenAi(endpoint, 'Done.', AbortSignal.timeout(1000))).rejects.toThrow()
  })

  const audioReply = (chunks: number[][], headers: Record<string, string>) =>
    new Response(
      new ReadableStream<Uint8Array>({
        start(controller) {
          for (const chunk of chunks) controller.enqueue(new Uint8Array(chunk))
          controller.close()
        },
      }),
      { headers },
    )

  it('streamed speech in PCM hands over whole samples as they arrive', async () => {
    const fetchMock = stub(
      audioReply([[1, 2, 3], [4, 5], [6]], {
        'content-type': 'audio/pcm',
        'x-sample-rate': '16000',
      }),
    )
    const heard: unknown[] = []
    await streamSpeechOpenAi(endpoint, 'Done.', AbortSignal.timeout(1000), 'pcm', (piece) =>
      heard.push('pcm' in piece ? [[...new Uint8Array(piece.pcm)], piece.sampleRate] : piece),
    )
    expect(heard).toEqual([
      [[1, 2], 16000],
      [[3, 4], 16000],
      [[5, 6], 16000],
    ])
    expect(JSON.parse(fetchMock.mock.calls[0]![1].body as string).response_format).toBe('pcm')
  })

  it('streamed speech in MP3 hands over each piece as it arrives', async () => {
    const fetchMock = stub(audioReply([[1, 2, 3], [], [4, 5]], { 'content-type': 'audio/mpeg' }))
    const heard: unknown[] = []
    await streamSpeechOpenAi(endpoint, 'Done.', AbortSignal.timeout(1000), 'mp3', (piece) =>
      heard.push('mp3' in piece ? [...new Uint8Array(piece.mp3)] : piece),
    )
    expect(heard).toEqual([
      [1, 2, 3],
      [4, 5],
    ])
    expect(JSON.parse(fetchMock.mock.calls[0]![1].body as string).response_format).toBe('mp3')
  })

  it('streamed speech refuses another format than it asked for, and a reply with no audio', async () => {
    const played = vi.fn()
    const soon = (): AbortSignal => AbortSignal.timeout(1000)
    stub(audioReply([[1, 2]], { 'content-type': 'audio/mpeg' }))
    await expect(streamSpeechOpenAi(endpoint, 'Done.', soon(), 'pcm', played)).rejects.toThrow(
      'not PCM',
    )
    stub(audioReply([[1, 2]], { 'content-type': 'audio/pcm' }))
    await expect(streamSpeechOpenAi(endpoint, 'Done.', soon(), 'mp3', played)).rejects.toThrow(
      'not MP3',
    )
    stub(audioReply([], { 'content-type': 'audio/pcm' }))
    await expect(streamSpeechOpenAi(endpoint, 'Done.', soon(), 'pcm', played)).rejects.toThrow(
      'no audio',
    )
    expect(played).not.toHaveBeenCalled()
  })

  it('a reply too quick to time leaves the format as it is', async () => {
    stub(audioReply([[1, 2]], { 'content-type': 'audio/pcm' }))
    const timed = vi.fn()
    await streamSpeechOpenAi(endpoint, 'Done.', AbortSignal.timeout(1000), 'pcm', vi.fn(), timed)
    expect(timed).toHaveBeenCalledExactlyOnceWith(null)
    expect(nextSpeechFormat('pcm', null)).toBe('pcm')
    expect(nextSpeechFormat('mp3', null)).toBe('mp3')
  })

  it('a stream that breaks off is still timed', async () => {
    const body = new ReadableStream<Uint8Array>({
      start(controller) {
        controller.enqueue(new Uint8Array(2))
        setTimeout(() => controller.enqueue(new Uint8Array(1000)), 50)
        setTimeout(() => controller.error(new Error('cut')), 400)
      },
    })
    stub(new Response(body, { headers: { 'content-type': 'audio/pcm' } }))
    const timed = vi.fn()
    await expect(
      streamSpeechOpenAi(endpoint, 'Done.', AbortSignal.timeout(2000), 'pcm', vi.fn(), timed),
    ).rejects.toThrow()
    expect(timed).toHaveBeenCalledOnce()
    expect(nextSpeechFormat('pcm', timed.mock.calls[0]![0] as number)).toBe('mp3')
  })

  it('the next reply is MP3 once PCM comes with little to spare, and PCM again on a fast link', () => {
    expect(nextSpeechFormat('pcm', 3000)).toBe('pcm')
    expect(nextSpeechFormat('pcm', 600)).toBe('mp3')
    expect(nextSpeechFormat('pcm', 250)).toBe('mp3')
    expect(nextSpeechFormat('mp3', 250)).toBe('mp3')
    expect(nextSpeechFormat('mp3', 520)).toBe('pcm')
  })

  it('a link is tried on its first quarter second: PCM needs twice its own rate', () => {
    const fast = createLinkTrial()
    expect(fast(4096, 1000)).toBe('wait')
    expect(fast(20_000, 1100)).toBe('wait')
    expect(fast(20_000, 1260)).toBe('fast')
    const slow = createLinkTrial()
    expect(slow(4096, 1000)).toBe('wait')
    expect(slow(3000, 1120)).toBe('wait')
    expect(slow(3000, 1250)).toBe('slow')
    const stalled = createLinkTrial()
    expect(stalled(4096, 1000)).toBe('wait')
    expect(stalled(4096, 1900)).toBe('slow')
  })

  it('a reply is cut after its first clause, unless what follows is too short to wait for', () => {
    expect(spokenPieces('The heading is bold now, and the body text is twelve points.')).toEqual([
      'The heading is bold now,',
      'and the body text is twelve points.',
    ])
    expect(spokenPieces('Made it bold, done.')).toEqual(['Made it bold, done.'])
    expect(spokenPieces('Nothing to change')).toEqual(['Nothing to change'])
  })

  it('a chat round carries the extra body fields and leaves tools out when there are none', async () => {
    const fetchMock = stub(
      Response.json({ choices: [{ message: { role: 'assistant', content: 'OK' } }], usage: {} }),
    )
    const { message } = await completeOpenAi(
      {
        ...endpoint,
        extra: { reasoning_effort: 'none' },
        headers: { 'X-Agent-Type': 'genoffice' },
      },
      { messages: [{ role: 'user', content: 'hi' }], tools: [] },
      AbortSignal.timeout(1000),
    )
    expect(message.content).toBe('OK')
    const [url, init] = fetchMock.mock.calls[0]!
    expect(url).toBe('https://speech.example/v1/chat/completions')
    expect((init.headers as Record<string, string>)['X-Agent-Type']).toBe('genoffice')
    const body = JSON.parse(init.body as string)
    expect(body.reasoning_effort).toBe('none')
    expect(body.model).toBe('m')
    expect('tools' in body).toBe(false)
  })

  it('turns the loop\u2019s messages into the main model\u2019s turns', () => {
    const { system, turns } = toAgentTurns([
      { role: 'system', content: 'rules' },
      {
        role: 'user',
        content: [
          { type: 'text', text: 'bold the title' },
          { type: 'image_url', image_url: { url: 'data:image/jpeg;base64,QUJD' } },
        ],
      },
      {
        role: 'assistant',
        content: null,
        reasoning_content: 'thinking',
        tool_calls: [
          {
            id: 'a',
            type: 'function',
            function: { name: 'apply_ops', arguments: '{"ops":[1]}' },
            signature: 'sig',
          },
          { id: 'b', type: 'function', function: { name: 'read_document', arguments: 'not json' } },
        ],
      },
      { role: 'tool', tool_call_id: 'a', content: 'done' },
      { role: 'tool', tool_call_id: 'b', content: 'text' },
      { role: 'user', content: 'and italic' },
    ])
    expect(system).toBe('rules')
    expect(turns).toEqual([
      { role: 'user', text: 'bold the title', images: [{ mime: 'image/jpeg', base64: 'QUJD' }] },
      {
        role: 'assistant',
        text: '',
        reasoning: 'thinking',
        toolCalls: [
          { id: 'a', name: 'apply_ops', input: { ops: [1] }, signature: 'sig' },
          { id: 'b', name: 'read_document', input: {} },
        ],
      },
      {
        role: 'tool',
        results: [
          { id: 'a', name: 'apply_ops', output: 'done' },
          { id: 'b', name: 'read_document', output: 'text' },
        ],
      },
      { role: 'user', text: 'and italic' },
    ])
  })
})
