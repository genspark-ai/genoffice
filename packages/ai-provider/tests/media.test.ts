import { afterEach, describe, expect, it, vi } from 'vitest'
import {
  AI_MEDIA_PROVIDERS,
  activeMediaConfig,
  activeMediaProvider,
  defaultAiMediaSettings,
  imageGenerationAvailable,
  mediaAnalysisAvailable,
  resolveAiMediaSettings,
} from '../src/media'
import {
  analyzeMediaWithProvider,
  generateImageWithProvider,
  sniffImageMime,
  testMediaProvider,
} from '../src/media-protocols'
import { defaultAiSettings, resolveAiSettings } from '../src/providers'
import type { AiSettings } from '../src/types'

afterEach(() => {
  vi.unstubAllGlobals()
})

const PNG = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 0])
const PNG_B64 = Buffer.from(PNG).toString('base64')

function withMedia(media: Partial<AiSettings['media']>): AiSettings {
  const base = defaultAiSettings()
  return { ...base, media: { ...base.media!, ...media } as AiSettings['media'] }
}

function openaiSettings(apiKey = 'sk-test', imageModel = 'gpt-image-2.6-sunburst'): AiSettings {
  const media = defaultAiMediaSettings()
  media.imageProvider = 'openai'
  media.analysisProvider = 'openai'
  media.providers.openai = { apiKey, imageModel, analysisModel: 'gpt-5.6-luna' }
  return withMedia(media)
}

describe('media settings', () => {
  // Ark model list 2026-10-12: Seedream 5.0 is a pro/flash pair, and both
  // 4.5 and 4.0 are flagged for retirement there. Pinned so a future edit
  // cannot quietly put a retired ID back or drop a live one.
  it('offers only Seedream IDs the Ark list still serves', () => {
    const doubao = AI_MEDIA_PROVIDERS.find((p) => p.id === 'doubao')!
    expect(doubao.imageModels).toEqual([
      'doubao-seedream-5-0-pro-260628',
      'doubao-seedream-5-0-flash-260915',
      'doubao-seedream-5-0-260128',
    ])
    expect(doubao.defaultImageModel).toBe('doubao-seedream-5-0-pro-260628')
  })

  // the settings UI seeds imageModel from defaultImageModel and offers
  // imageModels; a default outside its own list is a value the user cannot
  // pick back
  it('never defaults a provider to a model its own list does not offer', () => {
    for (const meta of AI_MEDIA_PROVIDERS) {
      if (!meta.imageModels.length) continue
      expect(meta.imageModels).toContain(meta.defaultImageModel)
    }
  })

  it('defaults every provider to its default models and genspark as the active one', () => {
    const media = defaultAiMediaSettings()
    expect(media.imageProvider).toBe('genspark')
    expect(media.analysisProvider).toBe('genspark')
    expect(media.videoAnalysisProvider).toBe('genspark')
    for (const meta of AI_MEDIA_PROVIDERS) {
      expect(media.providers[meta.id].imageModel).toBe(meta.defaultImageModel)
      expect(media.providers[meta.id].apiKey).toBe('')
    }
    expect(media.providers.custom.baseUrl).toBe('')
    expect(media.providers.openai.baseUrl).toBeUndefined()
  })

  it('migrates a saved gemini-4-argon analysis model while preserving custom base URLs', () => {
    const defaults = defaultAiMediaSettings()
    const migrated = resolveAiMediaSettings({
      providers: {
        ...defaults.providers,
        gemini: {
          ...defaults.providers.gemini,
          apiKey: 'AIza...',
          imageModel: 'gemini-nano-banana-3',
          analysisModel: 'gemini-4-argon',
        },
      },
    })
    expect(migrated.providers.gemini.analysisModel).toBe('gemini-4-carbon')
    expect(migrated.providers.gemini.imageModel).toBe('gemini-nano-banana-3')

    const custom = resolveAiMediaSettings({
      providers: {
        ...defaults.providers,
        gemini: {
          ...defaults.providers.gemini,
          apiKey: 'k',
          baseUrl: 'https://my-gateway.example/v1',
          analysisModel: 'gemini-4-argon',
        },
      },
    })
    expect(custom.providers.gemini.analysisModel).toBe('gemini-4-argon')
    expect(custom.providers.gemini.baseUrl).toBe('https://my-gateway.example/v1')
  })

  it('is carried by defaultAiSettings and healed in from a pre-media settings file', () => {
    const defaults = defaultAiSettings()
    expect(defaults.media?.imageProvider).toBe('genspark')
    const resolved = resolveAiSettings(
      { provider: 'genspark', providers: defaults.providers },
      defaultAiSettings(),
    )
    expect(resolved.media).toEqual(defaultAiMediaSettings())
  })

  it('merges and trims a stored media block over defaults', () => {
    const media = resolveAiMediaSettings({
      provider: 'gemini',
      providers: {
        gemini: { apiKey: ' AIza ', imageModel: ' gemini-3-pro-image ', analysisModel: '' },
      } as never,
    })
    // the pre-catalog single `provider` seeds both capabilities
    expect(media.imageProvider).toBe('gemini')
    expect(media.analysisProvider).toBe('gemini')
    expect(
      resolveAiMediaSettings({ imageProvider: 'doubao', analysisProvider: 'qwen' })
        .analysisProvider,
    ).toBe('qwen')
    // pre-split files used one vendor for all analysis
    expect(
      resolveAiMediaSettings({ imageProvider: 'doubao', analysisProvider: 'qwen' })
        .videoAnalysisProvider,
    ).toBe('qwen')
    expect(
      resolveAiMediaSettings({ analysisProvider: 'openai', videoAnalysisProvider: 'gemini' })
        .videoAnalysisProvider,
    ).toBe('gemini')
    expect(media.providers.gemini).toEqual({
      apiKey: 'AIza',
      imageModel: 'gemini-3-pro-image',
      analysisModel: '',
    })
    expect(media.providers.openai.imageModel).toBe('gpt-image-2.6-sunburst')
  })

  it('falls a saved image model that left the catalog back to the default', () => {
    const saved = (imageModel: string, baseUrl?: string) =>
      resolveAiMediaSettings({
        providers: { openai: { apiKey: 'sk', imageModel, analysisModel: '', baseUrl } },
      } as never).providers.openai.imageModel
    for (const retired of ['gpt-image-1', 'gpt-image-1.5', 'gpt-image-1-mini', 'dall-e-3']) {
      expect(saved(retired)).toBe('gpt-image-2.6-sunburst')
    }
    expect(saved('gpt-image-2')).toBe('gpt-image-2')
    expect(saved('gpt-image-2.5-flare')).toBe('gpt-image-2.5-flare')
    expect(saved('gpt-image-1', 'https://proxy.example/v1')).toBe('gpt-image-1')
    expect(
      resolveAiMediaSettings({
        providers: { custom: { apiKey: '', imageModel: 'flux', analysisModel: '', baseUrl: 'x' } },
      } as never).providers.custom.imageModel,
    ).toBe('flux')
  })

  it('sends no input_fidelity on a GPT Image 2.6 edit', async () => {
    const fetchMock = vi.fn(async () => jsonResponse({ data: [{ b64_json: PNG_B64 }] }))
    vi.stubGlobal('fetch', fetchMock)
    await generateImageWithProvider(
      'openai',
      { apiKey: 'sk-1', imageModel: 'gpt-image-2.6-sunburst', analysisModel: '' },
      { prompt: 'recolor', references: [{ bytes: PNG, mime: 'image/png' }] },
    )
    const [, init] = fetchMock.mock.calls[0] as unknown as [string, RequestInit]
    const keys: string[] = []
    ;(init.body as FormData).forEach((_value, key) => keys.push(key))
    expect(keys.sort()).toEqual(['image', 'model', 'prompt'])
  })

  it('tolerates non-string values in a hand-edited settings file', () => {
    const media = resolveAiMediaSettings({
      providers: {
        openai: { apiKey: 123, baseUrl: null, imageModel: 42, analysisModel: {} },
      },
    } as never)
    expect(media.providers.openai.apiKey).toBe('')
    expect(media.providers.openai.baseUrl).toBe('')
    expect(media.providers.openai.imageModel).toBe('gpt-image-2.6-sunburst')
  })

  it('activates a BYOK media provider per capability, only when usable and capable', () => {
    expect(activeMediaProvider(openaiSettings(), 'image')).toBe('openai')
    expect(activeMediaProvider(openaiSettings(), 'analysis')).toBe('openai')
    expect(activeMediaProvider(openaiSettings(''), 'image')).toBe('genspark')
    expect(activeMediaProvider(openaiSettings('   '), 'image')).toBe('genspark')
    const custom = defaultAiMediaSettings()
    custom.imageProvider = 'custom'
    expect(activeMediaProvider(withMedia(custom), 'image')).toBe('genspark')
    custom.providers.custom.baseUrl = 'http://localhost:1234/v1'
    expect(activeMediaProvider(withMedia(custom), 'image')).toBe('custom')
    expect(activeMediaProvider(withMedia(custom), 'analysis')).toBe('genspark')
    expect(activeMediaConfig(withMedia(custom), 'image')?.provider).toBe('custom')
    // MiniMax-M3 supports both image and video analysis
    const mm = defaultAiMediaSettings()
    mm.analysisProvider = 'minimax'
    mm.providers.minimax.apiKey = 'k'
    expect(activeMediaProvider(withMedia(mm), 'analysis')).toBe('minimax')
    mm.videoAnalysisProvider = 'minimax'
    expect(activeMediaProvider(withMedia(mm), 'video')).toBe('minimax')
    // DeepSeek reads images (V4.1 Flash vision) but takes no video
    const ds = defaultAiMediaSettings()
    ds.analysisProvider = 'deepseek'
    ds.providers.deepseek.apiKey = 'sk-ds'
    expect(activeMediaProvider(withMedia(ds), 'analysis')).toBe('deepseek')
    ds.videoAnalysisProvider = 'deepseek'
    expect(activeMediaProvider(withMedia(ds), 'video')).toBe('genspark')
    // OpenAI reads images but not video: as the video provider it falls back
    const oa = openaiSettings()
    oa.media!.videoAnalysisProvider = 'openai'
    expect(activeMediaProvider(oa, 'video')).toBe('genspark')
    oa.media!.videoAnalysisProvider = 'gemini'
    oa.media!.providers.gemini.apiKey = 'AIza'
    expect(activeMediaProvider(oa, 'video')).toBe('gemini')
    expect(activeMediaProvider({ media: undefined }, 'image')).toBe('genspark')
    expect(
      activeMediaProvider({ media: { imageProvider: 'nope', providers: {} } as never }, 'image'),
    ).toBe('genspark')
  })

  it('gates the tools on gsk login + toggle without BYOK, and on the BYOK model with it', () => {
    const genspark = defaultAiSettings()
    expect(imageGenerationAvailable(genspark, true)).toBe(true)
    expect(imageGenerationAvailable(genspark, false)).toBe(false)
    expect(imageGenerationAvailable({ ...genspark, gskToolsEnabled: false }, true)).toBe(false)
    expect(mediaAnalysisAvailable({ ...genspark, gskToolsEnabled: false }, true)).toBe(false)

    const byok = openaiSettings()
    expect(imageGenerationAvailable(byok, false)).toBe(true)
    expect(imageGenerationAvailable({ ...byok, gskToolsEnabled: false }, false)).toBe(true)
    expect(mediaAnalysisAvailable(byok, false)).toBe(true)
    // built-in vendors fall back to their default model; a custom endpoint
    // without a model for one capability disables that tool alone
    const noAnalysis = openaiSettings()
    noAnalysis.media!.providers.openai.analysisModel = ''
    expect(mediaAnalysisAvailable(noAnalysis, false)).toBe(true)
    const custom = defaultAiMediaSettings()
    custom.imageProvider = 'custom'
    custom.analysisProvider = 'custom'
    custom.providers.custom = {
      apiKey: '',
      baseUrl: 'http://localhost:1234/v1',
      imageModel: 'flux',
      analysisModel: '',
    }
    expect(mediaAnalysisAvailable(withMedia(custom), false)).toBe(false)
    expect(imageGenerationAvailable(withMedia(custom), false)).toBe(true)
    expect(imageGenerationAvailable(null, true)).toBe(true)
  })
})

describe('sniffImageMime', () => {
  it('reads the magic bytes and falls back to the declared type', () => {
    expect(sniffImageMime(PNG)).toBe('image/png')
    expect(sniffImageMime(new Uint8Array([0xff, 0xd8, 0xff, 0xe0, 0]))).toBe('image/jpeg')
    expect(sniffImageMime(new Uint8Array([1, 2, 3]), 'image/webp')).toBe('image/webp')
  })
})

function jsonResponse(body: unknown, status = 200): Response {
  return new Response(JSON.stringify(body), {
    status,
    headers: { 'content-type': 'application/json' },
  })
}

describe('generateImageWithProvider', () => {
  it('posts to the OpenAI Images API with a size derived from the aspect ratio and decodes b64_json', async () => {
    const fetchMock = vi.fn(async () => jsonResponse({ data: [{ b64_json: PNG_B64 }] }))
    vi.stubGlobal('fetch', fetchMock)
    const out = await generateImageWithProvider(
      'openai',
      { apiKey: 'sk-1', imageModel: 'gpt-image-2', analysisModel: '' },
      { prompt: 'a cat', aspectRatio: '16:9' },
    )
    expect(out.mime).toBe('image/png')
    expect(Array.from(out.bytes)).toEqual(Array.from(PNG))
    const [url, init] = fetchMock.mock.calls[0] as unknown as [string, RequestInit]
    expect(url).toBe('https://api.openai.com/v1/images/generations')
    expect((init.headers as Record<string, string>).Authorization).toBe('Bearer sk-1')
    expect(JSON.parse(init.body as string)).toEqual({
      model: 'gpt-image-2',
      prompt: 'a cat',
      n: 1,
      size: '1536x1024',
    })
  })

  it('uses the edits endpoint (multipart) when reference images are given', async () => {
    const fetchMock = vi.fn(async () => jsonResponse({ data: [{ b64_json: PNG_B64 }] }))
    vi.stubGlobal('fetch', fetchMock)
    await generateImageWithProvider(
      'custom',
      { apiKey: '', baseUrl: 'http://localhost:1234/v1/', imageModel: 'flux', analysisModel: '' },
      { prompt: 'remove background', references: [{ bytes: PNG, mime: 'image/png' }] },
    )
    const [url, init] = fetchMock.mock.calls[0] as unknown as [string, RequestInit]
    expect(url).toBe('http://localhost:1234/v1/images/edits')
    expect(init.body).toBeInstanceOf(FormData)
    const form = init.body as FormData
    expect(form.get('model')).toBe('flux')
    expect(form.get('image')).toBeInstanceOf(Blob)
    expect((init.headers as Record<string, string>).Authorization).toBeUndefined()
  })

  it('passes background=transparent only to gpt-image models', async () => {
    const fetchMock = vi.fn(async () => jsonResponse({ data: [{ b64_json: PNG_B64 }] }))
    vi.stubGlobal('fetch', fetchMock)
    await generateImageWithProvider(
      'openai',
      { apiKey: 'sk-1', imageModel: 'gpt-image-2.6-sunburst', analysisModel: '' },
      { prompt: 'a red icon', transparent: true },
    )
    let body = JSON.parse(
      (fetchMock.mock.calls[0] as unknown as [string, RequestInit])[1].body as string,
    )
    expect(body.background).toBe('transparent')
    // dall-e-3 and lookalike vendors reject the field — it must stay off their requests
    fetchMock.mockClear()
    await generateImageWithProvider(
      'openai',
      { apiKey: 'sk-1', imageModel: 'dall-e-3', analysisModel: '' },
      { prompt: 'a red icon', transparent: true },
    )
    body = JSON.parse(
      (fetchMock.mock.calls[0] as unknown as [string, RequestInit])[1].body as string,
    )
    expect(body.background).toBeUndefined()
  })

  it('passes background=transparent on gpt-image multipart edits', async () => {
    const fetchMock = vi.fn(async () => jsonResponse({ data: [{ b64_json: PNG_B64 }] }))
    vi.stubGlobal('fetch', fetchMock)
    await generateImageWithProvider(
      'openai',
      { apiKey: 'sk-1', imageModel: 'gpt-image-2.6-sunburst', analysisModel: '' },
      {
        prompt: 'isolate the icon',
        references: [{ bytes: PNG, mime: 'image/png' }],
        transparent: true,
      },
    )
    const [url, init] = fetchMock.mock.calls[0] as unknown as [string, RequestInit]
    expect(url).toBe('https://api.openai.com/v1/images/edits')
    expect((init.body as FormData).get('background')).toBe('transparent')
  })

  it('calls Gemini generateContent with IMAGE modality and reads inlineData back', async () => {
    const fetchMock = vi.fn(async () =>
      jsonResponse({
        candidates: [
          {
            content: {
              parts: [
                { text: 'here you go' },
                { inlineData: { mimeType: 'image/png', data: PNG_B64 } },
              ],
            },
          },
        ],
      }),
    )
    vi.stubGlobal('fetch', fetchMock)
    const out = await generateImageWithProvider(
      'gemini',
      { apiKey: 'AIza', imageModel: 'gemini-3.1-flash-image', analysisModel: '' },
      { prompt: 'a dog', aspectRatio: '9:16' },
    )
    expect(out.mime).toBe('image/png')
    const [url, init] = fetchMock.mock.calls[0] as unknown as [string, RequestInit]
    expect(url).toBe(
      'https://generativelanguage.googleapis.com/v1beta/models/gemini-3.1-flash-image:generateContent',
    )
    expect((init.headers as Record<string, string>)['x-goog-api-key']).toBe('AIza')
    const body = JSON.parse(init.body as string)
    expect(body.generationConfig).toEqual({
      responseModalities: ['TEXT', 'IMAGE'],
      imageConfig: { aspectRatio: '9:16' },
    })
  })

  it('routes imagen-* ids to :predict', async () => {
    const fetchMock = vi.fn(async () =>
      jsonResponse({ predictions: [{ bytesBase64Encoded: PNG_B64, mimeType: 'image/png' }] }),
    )
    vi.stubGlobal('fetch', fetchMock)
    await generateImageWithProvider(
      'gemini',
      { apiKey: 'AIza', imageModel: 'imagen-4.0-generate-001', analysisModel: '' },
      { prompt: 'a dog' },
    )
    const [url] = fetchMock.mock.calls[0] as unknown as [string]
    expect(url).toMatch(/imagen-4\.0-generate-001:predict$/)
  })

  it('surfaces HTTP errors with the body detail and refuses custom without a base URL', async () => {
    vi.stubGlobal(
      'fetch',
      vi.fn(async () => jsonResponse({ error: { message: 'invalid api key' } }, 401)),
    )
    await expect(
      generateImageWithProvider(
        'openai',
        { apiKey: 'bad', imageModel: 'gpt-image-2', analysisModel: '' },
        { prompt: 'x' },
      ),
    ).rejects.toThrow(/401.*invalid api key/)
    await expect(
      generateImageWithProvider(
        'custom',
        { apiKey: '', imageModel: 'm', analysisModel: '' },
        { prompt: 'x' },
      ),
    ).rejects.toThrow(/Base URL/)
  })
})

describe('generateImageWithProvider (vendor shapes)', () => {
  const cfg = (imageModel: string, baseUrl?: string) => ({
    apiKey: 'k',
    imageModel,
    analysisModel: '',
    ...(baseUrl ? { baseUrl } : {}),
  })

  it('Ark/Seedream: aspect ratio as size, b64 requested, references inline in the body', async () => {
    const fetchMock = vi.fn(async () => jsonResponse({ data: [{ b64_json: PNG_B64 }] }))
    vi.stubGlobal('fetch', fetchMock)
    await generateImageWithProvider('doubao', cfg('doubao-seedream-5-0-260128'), {
      prompt: 'a fox',
      aspectRatio: '16:9',
      references: [{ bytes: PNG, mime: 'image/png' }],
    })
    const [url, init] = fetchMock.mock.calls[0] as unknown as [string, RequestInit]
    expect(url).toBe('https://ark.cn-beijing.volces.com/api/v3/images/generations')
    const body = JSON.parse(init.body as string)
    expect(body).toMatchObject({ size: '16:9', response_format: 'b64_json', watermark: false })
    expect(body.image).toEqual([`data:image/png;base64,${PNG_B64}`])
  })

  it('Zhipu/CogView: fixed WxH grid, URL result downloaded, no edits', async () => {
    const fetchMock = vi.fn(async (url: string) =>
      url.endsWith('/images/generations')
        ? jsonResponse({ data: [{ url: 'https://cdn.example/x.png' }] })
        : new Response(PNG, { status: 200, headers: { 'content-type': 'image/png' } }),
    )
    vi.stubGlobal('fetch', fetchMock)
    const out = await generateImageWithProvider('glm', cfg('cogview-4-250304'), {
      prompt: 'a fox',
      aspectRatio: '9:16',
    })
    expect(out.mime).toBe('image/png')
    const [url, init] = fetchMock.mock.calls[0] as unknown as [string, RequestInit]
    expect(url).toBe('https://open.bigmodel.cn/api/paas/v4/images/generations')
    expect(JSON.parse(init.body as string).size).toBe('768x1344')
    expect((fetchMock.mock.calls[1] as unknown as [string])[0]).toBe('https://cdn.example/x.png')
    await expect(
      generateImageWithProvider('glm', cfg('cogview-4-250304'), {
        prompt: 'x',
        references: [{ bytes: PNG, mime: 'image/png' }],
      }),
    ).rejects.toThrow(/cannot edit/)
  })

  it('xAI: no size field, b64 requested', async () => {
    const fetchMock = vi.fn(async () => jsonResponse({ data: [{ b64_json: PNG_B64 }] }))
    vi.stubGlobal('fetch', fetchMock)
    await generateImageWithProvider('xai', cfg('grok-imagine-image-2.0'), {
      prompt: 'a fox',
      aspectRatio: '16:9',
    })
    const [url, init] = fetchMock.mock.calls[0] as unknown as [string, RequestInit]
    expect(url).toBe('https://api.x.ai/v1/images/generations')
    const body = JSON.parse(init.body as string)
    expect(body.size).toBeUndefined()
    expect(body.response_format).toBe('b64_json')
  })

  it('DashScope/Qwen-Image: multimodal-generation body, W*H size, image URL in output.choices', async () => {
    const fetchMock = vi.fn(async (url: string) =>
      url.includes('multimodal-generation')
        ? jsonResponse({
            output: {
              choices: [{ message: { content: [{ image: 'https://oss.example/q.png' }] } }],
            },
          })
        : new Response(PNG, { status: 200, headers: { 'content-type': 'image/png' } }),
    )
    vi.stubGlobal('fetch', fetchMock)
    await generateImageWithProvider(
      'qwen',
      cfg('qwen-image-plus', 'https://dashscope-intl.aliyuncs.com/compatible-mode/v1'),
      { prompt: 'a fox', aspectRatio: '4:3' },
    )
    const [url, init] = fetchMock.mock.calls[0] as unknown as [string, RequestInit]
    expect(url).toBe(
      'https://dashscope-intl.aliyuncs.com/api/v1/services/aigc/multimodal-generation/generation',
    )
    const body = JSON.parse(init.body as string)
    expect(body.model).toBe('qwen-image-plus')
    expect(body.input.messages[0].content[0].text).toBe('a fox')
    expect(body.parameters).toEqual({ n: 1, watermark: false, size: '1472*1104' })
  })

  it('MiniMax: image_generation with aspect_ratio and base64 result; base_resp errors surface', async () => {
    const fetchMock = vi.fn(async () =>
      jsonResponse({ data: { image_base64: [PNG_B64] }, base_resp: { status_code: 0 } }),
    )
    vi.stubGlobal('fetch', fetchMock)
    const out = await generateImageWithProvider('minimax', cfg('image-01'), {
      prompt: 'a fox',
      aspectRatio: '16:9',
    })
    expect(out.mime).toBe('image/png')
    const [url, init] = fetchMock.mock.calls[0] as unknown as [string, RequestInit]
    expect(url).toBe('https://api.minimax.io/v1/image_generation')
    expect(JSON.parse(init.body as string)).toMatchObject({
      model: 'image-01',
      aspect_ratio: '16:9',
      response_format: 'base64',
    })
    vi.stubGlobal(
      'fetch',
      vi.fn(async () => jsonResponse({ base_resp: { status_code: 1004, status_msg: 'auth' } })),
    )
    await expect(
      generateImageWithProvider('minimax', cfg('image-01'), { prompt: 'x' }),
    ).rejects.toThrow(/1004 auth/)
  })

  it('MiniMax H3-Image: OpenAI-Images shape on /v1/images/generations, b64 result', async () => {
    const fetchMock = vi.fn(async () => jsonResponse({ data: [{ b64_json: PNG_B64 }] }))
    vi.stubGlobal('fetch', fetchMock)
    const out = await generateImageWithProvider('minimax', cfg('MiniMax-H3-Image'), {
      prompt: 'a fox',
      aspectRatio: '16:9',
    })
    expect(out.mime).toBe('image/png')
    const [url, init] = fetchMock.mock.calls[0] as unknown as [string, RequestInit]
    expect(url).toBe('https://api.minimax.io/v1/images/generations')
    expect(JSON.parse(init.body as string)).toMatchObject({
      model: 'MiniMax-H3-Image',
      prompt: 'a fox',
      n: 1,
      // the documented default is 4K — explicitly kept at 2K
      area: '2K',
      response_format: 'b64_json',
      aspect_ratio: '16:9',
    })
  })

  it('MiniMax H3-Image: references ride /v1/images/edits as data URLs; URL result downloaded', async () => {
    const fetchMock = vi.fn(async (url: string) =>
      url.endsWith('/images/edits')
        ? jsonResponse({ data: [{ url: 'https://cdn.example/x.png' }] })
        : new Response(PNG, { status: 200, headers: { 'content-type': 'image/png' } }),
    )
    vi.stubGlobal('fetch', fetchMock)
    const out = await generateImageWithProvider('minimax', cfg('MiniMax-H3-Image-Highspeed'), {
      prompt: 'a fox in this style',
      references: [{ bytes: PNG, mime: 'image/png' }],
    })
    expect(out.mime).toBe('image/png')
    const [url, init] = fetchMock.mock.calls[0] as unknown as [string, RequestInit]
    expect(url).toBe('https://api.minimax.io/v1/images/edits')
    const body = JSON.parse(init.body as string)
    expect(body.model).toBe('MiniMax-H3-Image-Highspeed')
    expect(body.images).toEqual([{ image_url: `data:image/png;base64,${PNG_B64}` }])
    expect((fetchMock.mock.calls[1] as unknown as [string])[0]).toBe('https://cdn.example/x.png')
  })

  it('MiniMax H3-Image: more than 16 references refuses without a request', async () => {
    const fetchMock = vi.fn(async () => jsonResponse({ data: [{ b64_json: PNG_B64 }] }))
    vi.stubGlobal('fetch', fetchMock)
    await expect(
      generateImageWithProvider('minimax', cfg('MiniMax-H3-Image'), {
        prompt: 'x',
        references: Array.from({ length: 17 }, () => ({ bytes: PNG, mime: 'image/png' })),
      }),
    ).rejects.toThrow(/16 reference/)
    expect(fetchMock).not.toHaveBeenCalled()
  })
})

describe('analyzeMediaWithProvider', () => {
  it('sends images as data URLs through chat completions and rejects video for OpenAI-style providers', async () => {
    const fetchMock = vi.fn(async () =>
      jsonResponse({ choices: [{ message: { content: 'two cats' } }] }),
    )
    vi.stubGlobal('fetch', fetchMock)
    const config = { apiKey: 'sk', imageModel: '', analysisModel: 'gpt-5.6-luna' }
    const text = await analyzeMediaWithProvider('openai', config, {
      media: [{ bytes: PNG, mime: 'image/png' }],
      requirements: 'count the cats',
    })
    expect(text).toBe('two cats')
    const body = JSON.parse(
      (fetchMock.mock.calls[0] as unknown as [string, RequestInit])[1].body as string,
    )
    expect(body.model).toBe('gpt-5.6-luna')
    expect(body.messages[0].content[1].image_url.url).toBe(`data:image/png;base64,${PNG_B64}`)
    await expect(
      analyzeMediaWithProvider('openai', config, {
        media: [{ bytes: PNG, mime: 'video/mp4', name: 'clip.mp4' }],
        requirements: 'summarize',
      }),
    ).rejects.toThrow(/video and audio analysis needs/)
    expect(fetchMock).toHaveBeenCalledTimes(1)
  })

  it('sends video as a video_url part for vendors that take it (Qwen via compatible-mode)', async () => {
    const fetchMock = vi.fn(async () =>
      jsonResponse({ choices: [{ message: { content: 'a talk' } }] }),
    )
    vi.stubGlobal('fetch', fetchMock)
    const text = await analyzeMediaWithProvider(
      'qwen',
      { apiKey: 'k', imageModel: '', analysisModel: 'qwen3-vl-plus' },
      { media: [{ bytes: PNG, mime: 'video/mp4' }], requirements: 'summarize' },
    )
    expect(text).toBe('a talk')
    const [url, init] = fetchMock.mock.calls[0] as unknown as [string, RequestInit]
    expect(url).toBe('https://dashscope.aliyuncs.com/compatible-mode/v1/chat/completions')
    const body = JSON.parse(init.body as string)
    expect(body.messages[0].content[1]).toEqual({
      type: 'video_url',
      video_url: { url: `data:video/mp4;base64,${PNG_B64}` },
    })
    await expect(
      analyzeMediaWithProvider(
        'qwen',
        { apiKey: 'k', imageModel: '', analysisModel: 'qwen3-vl-plus' },
        { media: [{ bytes: PNG, mime: 'audio/mpeg' }], requirements: 'x' },
      ),
    ).rejects.toThrow(/audio analysis needs/)
  })

  it('inlines small media for Gemini and joins the text parts', async () => {
    const fetchMock = vi.fn(async () =>
      jsonResponse({ candidates: [{ content: { parts: [{ text: 'a ' }, { text: 'talk' }] } }] }),
    )
    vi.stubGlobal('fetch', fetchMock)
    const text = await analyzeMediaWithProvider(
      'gemini',
      { apiKey: 'AIza', imageModel: '', analysisModel: 'gemini-3.7-flash' },
      { media: [{ bytes: PNG, mime: 'video/mp4' }], requirements: 'summarize' },
    )
    expect(text).toBe('a talk')
    const body = JSON.parse(
      (fetchMock.mock.calls[0] as unknown as [string, RequestInit])[1].body as string,
    )
    expect(body.contents[0].parts[0].inline_data.mime_type).toBe('video/mp4')
    expect(body.contents[0].parts[1].text).toBe('summarize')
  })

  it('posts DeepSeek V4.1 Flash images to the direct API and rejects video', async () => {
    const fetchMock = vi.fn(async () =>
      jsonResponse({ choices: [{ message: { content: 'a logo' } }] }),
    )
    vi.stubGlobal('fetch', fetchMock)
    const config = { apiKey: 'sk-ds', imageModel: '', analysisModel: 'deepseek-flash' }
    const text = await analyzeMediaWithProvider('deepseek', config, {
      media: [{ bytes: PNG, mime: 'image/png' }],
      requirements: 'what is this',
    })
    expect(text).toBe('a logo')
    const [url, init] = fetchMock.mock.calls[0] as unknown as [string, RequestInit]
    expect(url).toBe('https://api.deepseek.com/v1/chat/completions')
    expect((init.headers as Record<string, string>).Authorization).toBe('Bearer sk-ds')
    const body = JSON.parse(init.body as string)
    expect(body.model).toBe('deepseek-flash')
    expect(body.messages[0].content[1].image_url.url).toBe(`data:image/png;base64,${PNG_B64}`)
    await expect(
      analyzeMediaWithProvider('deepseek', config, {
        media: [{ bytes: PNG, mime: 'video/mp4', name: 'clip.mp4' }],
        requirements: 'summarize',
      }),
    ).rejects.toThrow(/video and audio analysis needs/)
    expect(fetchMock).toHaveBeenCalledTimes(1)
  })

  it('sends a fresh x-opencode-session only to custom endpoints on opencode.ai', async () => {
    const fetchMock = vi.fn(async (_url: string, _init: RequestInit) =>
      jsonResponse({ choices: [{ message: { content: 'blue and green' } }] }),
    )
    vi.stubGlobal('fetch', fetchMock)
    const config = {
      apiKey: 'oc-key',
      baseUrl: 'https://opencode.ai/inference/go/openai/v1',
      imageModel: '',
      analysisModel: 'deepseek-v4.1-flash',
    }
    const input = {
      media: [{ bytes: PNG, mime: 'image/png' }],
      requirements: 'What colors are in this image?',
    }
    const text = await analyzeMediaWithProvider('custom', config, input)
    expect(text).toBe('blue and green')
    const [url, init] = fetchMock.mock.calls[0]
    expect(url).toBe(`${config.baseUrl}/chat/completions`)
    const headers = new Headers(init.headers)
    expect(headers.get('Authorization')).toBe('Bearer oc-key')
    const first = headers.get('x-opencode-session')
    expect(first).toMatch(/^[0-9a-f-]{36}$/)
    const body = JSON.parse(init.body as string)
    expect(body.model).toBe('deepseek-v4.1-flash')
    expect(body.messages[0].content[1].image_url.url).toBe(`data:image/png;base64,${PNG_B64}`)

    await analyzeMediaWithProvider('custom', config, input)
    const second = new Headers(fetchMock.mock.calls[1][1].headers).get('x-opencode-session')
    expect(second).toMatch(/^[0-9a-f-]{36}$/)
    expect(second).not.toBe(first)

    const other = { ...config, baseUrl: 'https://example.com/v1' }
    await analyzeMediaWithProvider('custom', other, input)
    expect(new Headers(fetchMock.mock.calls[2][1].headers).has('x-opencode-session')).toBe(false)
  })
})

describe('testMediaProvider', () => {
  it('lists models as a credential check and reports failures as text', async () => {
    const fetchMock = vi.fn(async () => jsonResponse({ data: [] }))
    vi.stubGlobal('fetch', fetchMock)
    expect(
      await testMediaProvider('openai', { apiKey: 'sk', imageModel: '', analysisModel: '' }),
    ).toEqual({ ok: true })
    expect((fetchMock.mock.calls[0] as unknown as [string])[0]).toBe(
      'https://api.openai.com/v1/models',
    )
    vi.stubGlobal(
      'fetch',
      vi.fn(async () => jsonResponse({ error: 'nope' }, 403)),
    )
    const failed = await testMediaProvider('gemini', {
      apiKey: 'x',
      imageModel: '',
      analysisModel: '',
    })
    expect(failed.ok).toBe(false)
    expect(failed.error).toMatch(/403/)
  })
})

describe('endpoint composition with a query string in the base URL', () => {
  it('BFL probes with x-key against credits and fails on an unauthenticated response', async () => {
    const fetchMock = vi.fn(async () => jsonResponse({ detail: 'Not authenticated' }, 403))
    vi.stubGlobal('fetch', fetchMock)
    const res = await testMediaProvider('bfl', {
      apiKey: 'k',
      imageModel: '',
      analysisModel: '',
    })
    expect(res.ok).toBe(false)
    expect(res.error).toMatch(/403/)
    const [url, init] = fetchMock.mock.calls[0] as unknown as [string, RequestInit]
    expect(url).toBe('https://api.bfl.ai/v1/credits')
    expect((init.headers as Record<string, string>)['x-key']).toBe('k')
  })

  it('BFL accepts only a 200 from the credits probe', async () => {
    vi.stubGlobal(
      'fetch',
      vi.fn(async () => jsonResponse({ credits: 12.5 })),
    )
    const ok = await testMediaProvider('bfl', {
      apiKey: 'good',
      imageModel: '',
      analysisModel: '',
    })
    expect(ok).toEqual({ ok: true })
    // a malformed key is rejected with 422, which is not a valid-key answer
    vi.stubGlobal(
      'fetch',
      vi.fn(async () => jsonResponse({ detail: 'Invalid API key format' }, 422)),
    )
    const rejected = await testMediaProvider('bfl', {
      apiKey: 'bad',
      imageModel: '',
      analysisModel: '',
    })
    expect(rejected.ok).toBe(false)
    expect(rejected.error).toMatch(/422/)
  })

  it('Microsoft probes with api-key so a bad key fails instead of passing as 404', async () => {
    const fetchMock = vi.fn(async () => jsonResponse({ error: 'unauthorized' }, 401))
    vi.stubGlobal('fetch', fetchMock)
    const res = await testMediaProvider('microsoft', {
      apiKey: 'bad',
      baseUrl: 'https://res.services.ai.azure.com',
      imageModel: '',
      analysisModel: '',
    })
    expect(res.ok).toBe(false)
    const [, init] = fetchMock.mock.calls[0] as unknown as [string, RequestInit]
    const headers = init.headers as Record<string, string>
    expect(headers['api-key']).toBe('bad')
    expect(headers.authorization).toBeUndefined()
  })

  /** gateway-style base: a path prefix and a pinned query parameter */
  const queryBase = 'https://gw.example.com/v1?key=abc'

  it('keeps the query when appending the images path to a custom base', async () => {
    const fetchMock = vi.fn(async () => jsonResponse({ data: [{ b64_json: PNG_B64 }] }))
    vi.stubGlobal('fetch', fetchMock)
    await generateImageWithProvider(
      'custom',
      { apiKey: '', baseUrl: queryBase, imageModel: 'flux', analysisModel: '' },
      { prompt: 'a cat' },
    )
    expect((fetchMock.mock.calls[0] as unknown as [string])[0]).toBe(
      'https://gw.example.com/v1/images/generations?key=abc',
    )
  })

  it('keeps the query when appending the chat path to a custom base', async () => {
    const fetchMock = vi.fn(async () => jsonResponse({ choices: [{ message: { content: 'ok' } }] }))
    vi.stubGlobal('fetch', fetchMock)
    await analyzeMediaWithProvider(
      'custom',
      { apiKey: '', baseUrl: queryBase, imageModel: '', analysisModel: 'vision-1' },
      { media: [{ bytes: PNG, mime: 'image/png' }], requirements: 'describe' },
    )
    expect((fetchMock.mock.calls[0] as unknown as [string])[0]).toBe(
      'https://gw.example.com/v1/chat/completions?key=abc',
    )
  })

  it('appends the path of a trailing-slash base without query (unchanged)', async () => {
    const fetchMock = vi.fn(async () => jsonResponse({ data: [{ b64_json: PNG_B64 }] }))
    vi.stubGlobal('fetch', fetchMock)
    await generateImageWithProvider(
      'custom',
      { apiKey: '', baseUrl: 'http://localhost:1234/v1/', imageModel: 'flux', analysisModel: '' },
      { prompt: 'a cat' },
    )
    expect((fetchMock.mock.calls[0] as unknown as [string])[0]).toBe(
      'http://localhost:1234/v1/images/generations',
    )
  })

  it('rides the compatible-mode suffix on the path, keeping the query (qwen chat)', async () => {
    const fetchMock = vi.fn(async () => jsonResponse({ choices: [{ message: { content: 'ok' } }] }))
    vi.stubGlobal('fetch', fetchMock)
    await analyzeMediaWithProvider(
      'qwen',
      {
        apiKey: 'k',
        baseUrl: 'https://gw.example.com/ds?key=abc',
        imageModel: '',
        analysisModel: 'qwen3-vl-plus',
      },
      { media: [{ bytes: PNG, mime: 'image/png' }], requirements: 'describe' },
    )
    expect((fetchMock.mock.calls[0] as unknown as [string])[0]).toBe(
      'https://gw.example.com/ds/compatible-mode/v1/chat/completions?key=abc',
    )
  })

  it('builds the DashScope generation URL on the path, keeping the query (qwen image)', async () => {
    const fetchMock = vi.fn(async (url: string) =>
      url.includes('multimodal-generation')
        ? jsonResponse({
            output: {
              choices: [{ message: { content: [{ image: 'https://oss.example/q.png' }] } }],
            },
          })
        : new Response(PNG, { status: 200, headers: { 'content-type': 'image/png' } }),
    )
    vi.stubGlobal('fetch', fetchMock)
    await generateImageWithProvider(
      'qwen',
      {
        apiKey: 'k',
        baseUrl: 'https://gw.example.com/ds?key=abc',
        imageModel: 'qwen-image-plus',
        analysisModel: '',
      },
      { prompt: 'a fox' },
    )
    expect((fetchMock.mock.calls[0] as unknown as [string])[0]).toBe(
      'https://gw.example.com/ds/api/v1/services/aigc/multimodal-generation/generation?key=abc',
    )
  })

  it('reduces a pasted compatible-mode URL that carries a query to the DashScope root', async () => {
    const fetchMock = vi.fn(async (url: string) =>
      url.includes('multimodal-generation')
        ? jsonResponse({
            output: {
              choices: [{ message: { content: [{ image: 'https://oss.example/q.png' }] } }],
            },
          })
        : new Response(PNG, { status: 200, headers: { 'content-type': 'image/png' } }),
    )
    vi.stubGlobal('fetch', fetchMock)
    await generateImageWithProvider(
      'qwen',
      {
        apiKey: 'k',
        baseUrl: 'https://dashscope.aliyuncs.com/compatible-mode/v1?x=1',
        imageModel: 'qwen-image-plus',
        analysisModel: '',
      },
      { prompt: 'a fox' },
    )
    expect((fetchMock.mock.calls[0] as unknown as [string])[0]).toBe(
      'https://dashscope.aliyuncs.com/api/v1/services/aigc/multimodal-generation/generation?x=1',
    )
  })

  it('keeps the query when composing the Gemini generateContent URL', async () => {
    const fetchMock = vi.fn(async () =>
      jsonResponse({
        candidates: [
          { content: { parts: [{ inlineData: { mimeType: 'image/png', data: PNG_B64 } }] } },
        ],
      }),
    )
    vi.stubGlobal('fetch', fetchMock)
    await generateImageWithProvider(
      'gemini',
      {
        apiKey: 'AIza',
        baseUrl: 'https://gw.example.com/v1beta?key=abc',
        imageModel: 'gemini-3.1-flash-image',
        analysisModel: '',
      },
      { prompt: 'a dog' },
    )
    expect((fetchMock.mock.calls[0] as unknown as [string])[0]).toBe(
      'https://gw.example.com/v1beta/models/gemini-3.1-flash-image:generateContent?key=abc',
    )
  })

  it('keeps the query when composing the Gemini inline-analysis URL', async () => {
    const fetchMock = vi.fn(async () =>
      jsonResponse({ candidates: [{ content: { parts: [{ text: 'a cat' }] } }] }),
    )
    vi.stubGlobal('fetch', fetchMock)
    await analyzeMediaWithProvider(
      'gemini',
      {
        apiKey: 'AIza',
        baseUrl: 'https://gw.example.com/v1beta?key=abc',
        imageModel: '',
        analysisModel: 'gemini-3.8-flash',
      },
      { media: [{ bytes: PNG, mime: 'image/png' }], requirements: 'describe' },
    )
    expect((fetchMock.mock.calls[0] as unknown as [string])[0]).toBe(
      'https://gw.example.com/v1beta/models/gemini-3.8-flash:generateContent?key=abc',
    )
  })

  it('uploads through the Files API on the path and keeps the query for oversized media', async () => {
    // one byte over the inline cap forces the Files API route
    const huge = new Uint8Array(18 * 1024 * 1024 + 1)
    const fetchMock = vi.fn(async (url: string) => {
      if (url.includes('/upload/session')) {
        return jsonResponse({
          file: { state: 'ACTIVE', uri: 'https://files.example/1', mimeType: 'video/mp4' },
        })
      }
      if (url.includes('/upload/')) {
        return new Response('', {
          status: 200,
          headers: { 'x-goog-upload-url': 'https://gw.example.com/upload/session?up=1' },
        })
      }
      return jsonResponse({ candidates: [{ content: { parts: [{ text: 'a summary' }] } }] })
    })
    vi.stubGlobal('fetch', fetchMock)
    const text = await analyzeMediaWithProvider(
      'gemini',
      {
        apiKey: 'AIza',
        baseUrl: 'https://gw.example.com/v1beta?key=abc',
        imageModel: '',
        analysisModel: 'gemini-3.8-flash',
      },
      { media: [{ bytes: huge, mime: 'video/mp4', name: 'clip.mp4' }], requirements: 'summarize' },
    )
    expect(text).toBe('a summary')
    const urls = fetchMock.mock.calls.map((c) => (c as unknown as [string])[0])
    expect(urls[0]).toBe('https://gw.example.com/upload/v1beta/files?key=abc')
    expect(urls[1]).toBe('https://gw.example.com/upload/session?up=1')
    expect(urls[2]).toBe(
      'https://gw.example.com/v1beta/models/gemini-3.8-flash:generateContent?key=abc',
    )
  })
})

describe('a failed media request does not buffer the whole error body', () => {
  /** an error body far larger than any diagnostic needs; counts what the reader pulls */
  function hugeErrorBody(): { response: Response; pulled: () => number } {
    const chunk = new TextEncoder().encode('x'.repeat(64 * 1024))
    const chunks = 64
    let sent = 0
    const body = new ReadableStream<Uint8Array>({
      pull(controller) {
        if (sent >= chunks) return controller.close()
        sent += 1
        controller.enqueue(chunk)
      },
    })
    return {
      response: new Response(body, { status: 500 }),
      pulled: () => sent * chunk.byteLength,
    }
  }

  it('reads only the diagnostic prefix of an analysis failure', async () => {
    const { response, pulled } = hugeErrorBody()
    vi.stubGlobal(
      'fetch',
      vi.fn(async () => response),
    )
    await expect(
      analyzeMediaWithProvider(
        'openai',
        { apiKey: 'sk', imageModel: '', analysisModel: 'gpt-5.6-luna' },
        { media: [{ bytes: PNG, mime: 'image/png', name: 'logo.png' }], requirements: 'describe' },
      ),
    ).rejects.toThrow(/Media analysis failed: 500/)
    // httpBodyDetail keeps 500 characters; the rest of the 4 MB body is never buffered
    expect(pulled()).toBeLessThanOrEqual(128 * 1024)
  })

  it('reads only the diagnostic prefix of a credential-test failure', async () => {
    const { response, pulled } = hugeErrorBody()
    vi.stubGlobal(
      'fetch',
      vi.fn(async () => response),
    )
    const failed = await testMediaProvider('openai', {
      apiKey: 'sk',
      imageModel: '',
      analysisModel: '',
    })
    expect(failed.ok).toBe(false)
    expect(failed.error).toMatch(/500/)
    expect(pulled()).toBeLessThanOrEqual(128 * 1024)
  })
})
describe('generateImageWithProvider (stability & bfl)', () => {
  const cfg = (imageModel: string, baseUrl?: string) => ({
    apiKey: 'k',
    imageModel,
    analysisModel: '',
    ...(baseUrl ? { baseUrl } : {}),
  })
  const pngResponse = () =>
    new Response(PNG, { status: 200, headers: { 'content-type': 'image/png' } })

  afterEach(() => {
    vi.unstubAllGlobals()
  })

  it('Stability: multipart to the model endpoint, image bytes back', async () => {
    const fetchMock = vi.fn(async () => pngResponse())
    vi.stubGlobal('fetch', fetchMock)
    const out = await generateImageWithProvider('stability', cfg('stable-image-ultra'), {
      prompt: 'a fox',
      aspectRatio: '16:9',
    })
    expect(out.mime).toBe('image/png')
    const [url, init] = fetchMock.mock.calls[0] as unknown as [string, RequestInit]
    expect(url).toBe('https://api.stability.ai/v2beta/stable-image/generate/ultra')
    expect((init.headers as Record<string, string>).Accept).toBe('image/*')
    const form = init.body as FormData
    expect(form.get('prompt')).toBe('a fox')
    expect(form.get('output_format')).toBe('png')
    expect(form.get('aspect_ratio')).toBe('16:9')
    expect(form.get('model')).toBeNull()
  })

  it('Stability: an sd3.5 id rides the sd3 endpoint with a model field; unknown ids refuse', async () => {
    const fetchMock = vi.fn(async () => pngResponse())
    vi.stubGlobal('fetch', fetchMock)
    await generateImageWithProvider('stability', cfg('sd3.5-large'), { prompt: 'a fox' })
    const [url, init] = fetchMock.mock.calls[0] as unknown as [string, RequestInit]
    expect(url).toBe('https://api.stability.ai/v2beta/stable-image/generate/sd3')
    expect((init.body as FormData).get('model')).toBe('sd3.5-large')
    await expect(
      generateImageWithProvider('stability', cfg('sd-1.x'), { prompt: 'x' }),
    ).rejects.toThrow(/Unknown Stability/)
  })

  it('BFL: submit, poll to Ready, download the sample', async () => {
    const fetchMock = vi.fn(async (url: string) =>
      url.endsWith('/v1/flux-2-pro')
        ? jsonResponse({ id: 'job-1', polling_url: 'https://api.bfl.ai/v1/get_result?id=job-1' })
        : url.includes('get_result')
          ? jsonResponse({ status: 'Ready', result: { sample: 'https://cdn.bfl.example/out.png' } })
          : pngResponse(),
    )
    vi.stubGlobal('fetch', fetchMock)
    const out = await generateImageWithProvider('bfl', cfg('flux-2-pro'), {
      prompt: 'a fox',
      aspectRatio: '9:16',
    })
    expect(out.mime).toBe('image/png')
    const [submitUrl, submitInit] = fetchMock.mock.calls[0] as unknown as [string, RequestInit]
    expect(submitUrl).toBe('https://api.bfl.ai/v1/flux-2-pro')
    expect((submitInit.headers as Record<string, string>)['x-key']).toBe('k')
    // FLUX.2 Pro takes width/height, not aspect_ratio
    expect(JSON.parse(submitInit.body as string)).toEqual({
      prompt: 'a fox',
      width: 576,
      height: 1024,
    })
    const pollInit = fetchMock.mock.calls[1] as unknown as [string, RequestInit]
    expect(pollInit[0]).toBe('https://api.bfl.ai/v1/get_result?id=job-1')
    expect((pollInit[1].headers as Record<string, string>)['x-key']).toBe('k')
    expect(fetchMock.mock.calls[2]![0]).toBe('https://cdn.bfl.example/out.png')
  })

  it('BFL: a moderated or errored job surfaces as a failure', async () => {
    const fetchMock = vi.fn(async (url: string) =>
      url.endsWith('/v1/flux-2-pro')
        ? jsonResponse({ id: 'job-1', polling_url: 'https://api.bfl.ai/v1/get_result?id=job-1' })
        : jsonResponse({ status: 'Content Moderated' }),
    )
    vi.stubGlobal('fetch', fetchMock)
    await expect(
      generateImageWithProvider(
        'bfl',
        { apiKey: 'k', baseUrl: 'https://api.bfl.ai', imageModel: 'flux-2-pro', analysisModel: '' },
        { prompt: 'a fox' },
      ),
    ).rejects.toThrow(/Content Moderated/)
    await expect(
      generateImageWithProvider('bfl', cfg('flux-2-pro'), {
        prompt: 'x',
        references: [{ bytes: PNG, mime: 'image/png' }],
      }),
    ).rejects.toThrow(/cannot edit/)
  })

  it('BFL: a non-OK poll response fails instead of polling until the timeout', async () => {
    const fetchMock = vi.fn(async (url: string) =>
      url.endsWith('/v1/flux-2-pro')
        ? jsonResponse({ id: 'job-1', polling_url: 'https://api.bfl.ai/v1/get_result?id=job-1' })
        : jsonResponse({ detail: 'Not authenticated' }, 401),
    )
    vi.stubGlobal('fetch', fetchMock)
    await expect(
      generateImageWithProvider('bfl', cfg('flux-2-pro'), { prompt: 'a fox' }),
    ).rejects.toThrow(/401/)
    expect(fetchMock).toHaveBeenCalledTimes(2)
  })
})
describe('generateImageWithProvider (mai)', () => {
  const cfg = (imageModel: string) => ({
    apiKey: 'k',
    imageModel,
    analysisModel: '',
    baseUrl: 'https://res.services.ai.azure.com',
  })

  afterEach(() => {
    vi.unstubAllGlobals()
  })

  it('generations: JSON to /mai/v1/images/generations with the api-key header and a pixel size', async () => {
    const fetchMock = vi.fn(async () => jsonResponse({ data: [{ b64_json: PNG_B64 }] }))
    vi.stubGlobal('fetch', fetchMock)
    const out = await generateImageWithProvider('microsoft', cfg('MAI-Image-2.6'), {
      prompt: 'a fox',
      aspectRatio: '16:9',
    })
    expect(out.mime).toBe('image/png')
    const [url, init] = fetchMock.mock.calls[0] as unknown as [string, RequestInit]
    expect(url).toBe('https://res.services.ai.azure.com/mai/v1/images/generations')
    expect((init.headers as Record<string, string>)['api-key']).toBe('k')
    expect(JSON.parse(init.body as string)).toEqual({
      model: 'MAI-Image-2.6',
      prompt: 'a fox',
      width: 1344,
      height: 768,
    })
  })

  it('edits: references ride /mai/v1/images/edits as repeated image fields; over five refuses', async () => {
    const fetchMock = vi.fn(async () => jsonResponse({ data: [{ b64_json: PNG_B64 }] }))
    vi.stubGlobal('fetch', fetchMock)
    await generateImageWithProvider('microsoft', cfg('MAI-Image-2.6'), {
      prompt: 'combine',
      references: [
        { bytes: PNG, mime: 'image/png', name: 'a.png' },
        { bytes: PNG, mime: 'image/png', name: 'b.png' },
      ],
    })
    const [url, init] = fetchMock.mock.calls[0] as unknown as [string, RequestInit]
    expect(url).toBe('https://res.services.ai.azure.com/mai/v1/images/edits')
    expect((init.headers as Record<string, string>)['api-key']).toBe('k')
    const form = init.body as FormData
    expect(form.get('model')).toBe('MAI-Image-2.6')
    expect(form.get('prompt')).toBe('combine')
    expect(form.getAll('image')).toHaveLength(2)
    await expect(
      generateImageWithProvider('microsoft', cfg('MAI-Image-2.6'), {
        prompt: 'x',
        references: Array.from({ length: 6 }, () => ({ bytes: PNG, mime: 'image/png' })),
      }),
    ).rejects.toThrow(/at most 5/)
  })

  it('an unmapped or auto aspect ratio omits width/height and the service picks its default', async () => {
    const fetchMock = vi.fn(async () => jsonResponse({ data: [{ b64_json: PNG_B64 }] }))
    vi.stubGlobal('fetch', fetchMock)
    await generateImageWithProvider('microsoft', cfg('MAI-Image-2.5'), {
      prompt: 'a fox',
      aspectRatio: '21:9',
    })
    const [, init] = fetchMock.mock.calls[0] as unknown as [string, RequestInit]
    expect(JSON.parse(init.body as string)).toEqual({ model: 'MAI-Image-2.5', prompt: 'a fox' })
  })

  it('BFL: FLUX 3 Image keeps aspect_ratio, and a Failed job is terminal', async () => {
    const fetchMock = vi.fn(async (url: string) =>
      url.endsWith('/v1/flux-3-image')
        ? jsonResponse({ id: 'job-2', polling_url: 'https://api.bfl.ai/v1/get_result?id=job-2' })
        : url.includes('get_result')
          ? jsonResponse({
              status: 'Ready',
              result: { sample: 'https://cdn.bfl.example/flux3.png' },
            })
          : new Response(PNG, { status: 200, headers: { 'content-type': 'image/png' } }),
    )
    vi.stubGlobal('fetch', fetchMock)
    await generateImageWithProvider(
      'bfl',
      { apiKey: 'k', baseUrl: 'https://api.bfl.ai', imageModel: 'flux-3-image', analysisModel: '' },
      {
        prompt: 'a fox',
        aspectRatio: '16:9',
      },
    )
    const [submitUrl, submitInit] = fetchMock.mock.calls[0] as unknown as [string, RequestInit]
    expect(submitUrl).toBe('https://api.bfl.ai/v1/flux-3-image')
    expect(JSON.parse(submitInit.body as string)).toEqual({ prompt: 'a fox', aspect_ratio: '16:9' })

    const failedMock = vi.fn(async (url: string) =>
      url.includes('get_result')
        ? jsonResponse({ status: 'Failed' })
        : jsonResponse({ id: 'job-3', polling_url: 'https://api.bfl.ai/v1/get_result?id=job-3' }),
    )
    vi.stubGlobal('fetch', failedMock)
    await expect(
      generateImageWithProvider(
        'bfl',
        { apiKey: 'k', baseUrl: 'https://api.bfl.ai', imageModel: 'flux-2-pro', analysisModel: '' },
        { prompt: 'a fox' },
      ),
    ).rejects.toThrow(/Failed/)
  })
})
