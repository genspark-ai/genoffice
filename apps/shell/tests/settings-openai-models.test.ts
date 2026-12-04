/**
 * @vitest-environment jsdom
 */
import { createServer } from 'node:http'
import type { AddressInfo } from 'node:net'
import { act, createElement } from 'react'
import { createRoot } from 'react-dom/client'
import type { Root } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { AI_PROVIDERS, defaultAiSettings, getProviderAdapter } from '@genoffice/ai-provider'
import { listCustomModels } from '@genoffice/ai-provider/custom-models'
import type { AiSettings, CodexModelCatalog } from '@genoffice/ai-provider'
import type { HomeApi } from '../src/shared/home-api'
import { LocaleProvider } from '../src/renderer/src/locale'
import { SettingsModal } from '../src/renderer/src/SettingsModal'

const actEnvironment = globalThis as typeof globalThis & { IS_REACT_ACT_ENVIRONMENT?: boolean }
actEnvironment.IS_REACT_ACT_ENVIRONMENT = true

let host: HTMLDivElement
let root: Root
let setAiSettings: ReturnType<typeof vi.fn>
let discoveryCalls: Array<{ baseUrl: string; apiKey: string | undefined }>
let nextCatalog: () => Promise<CodexModelCatalog>

beforeEach(() => {
  vi.useFakeTimers()
  discoveryCalls = []
  nextCatalog = async () => ({ models: [], defaultModel: '' })
  setAiSettings = vi.fn(async () => undefined)
  host = document.createElement('div')
  document.body.append(host)
  root = createRoot(host)
})

afterEach(() => {
  act(() => root.unmount())
  host.remove()
  vi.unstubAllGlobals()
  vi.useRealTimers()
})

function openAiSettings(
  options: { apiKey?: string; baseUrl?: string; model?: string } = {},
): AiSettings {
  const settings = defaultAiSettings()
  settings.provider = 'openai'
  settings.providers.openai = {
    apiKey: options.apiKey ?? 'sk-test-openai',
    model: options.model ?? 'gpt-6.1-terra',
    baseUrl: options.baseUrl,
  }
  return settings
}

function buildCatalog(): ReturnType<HomeApi['getAiProviders']> {
  return AI_PROVIDERS.map((meta) => {
    let defaultBaseUrl = ''
    if (meta.id !== 'genspark' && !meta.needsBaseUrl && !meta.needsCliPath) {
      defaultBaseUrl = getProviderAdapter(meta.id).resolveEndpoint({
        apiKey: '',
        model: meta.defaultModel,
      }).baseUrl
    }
    return { ...meta, defaultBaseUrl }
  })
}

function installApi(settings: AiSettings): void {
  window.aiOffice = {
    getTheme: async () => 'system',
    getDefaultSaveDir: async () => '',
    getAnalyticsEnabled: async () => true,
    setAnalyticsEnabled: async () => true,
    getAiPanelPrefs: async () => ({ fontSize: 'medium', customFontSize: 14, spellcheck: true }),
    setAiPanelPrefs: async (patch: unknown) => patch,
    getUpdateChannel: async () => 'stable',
    getAppVersion: async () => '1.0.0',
    githubStars: async () => null,
    getAiProviders: buildCatalog,
    getAiSettings: async () => settings,
    setAiSettings,
    getCustomModels: (baseUrl: string, apiKey?: string) => {
      discoveryCalls.push({ baseUrl, apiKey })
      return nextCatalog()
    },
  } as unknown as HomeApi
}

async function openAiPane(): Promise<void> {
  await act(async () => {
    root.render(
      createElement(
        LocaleProvider,
        { initial: 'en' },
        createElement(SettingsModal, {
          status: null,
          loggingOut: false,
          loginWaiting: false,
          loginUrl: null,
          urlCopied: false,
          onOpenLoginUrl: vi.fn(),
          onCopyLoginUrl: vi.fn(),
          onClose: vi.fn(),
          onLogin: vi.fn(),
          onLogout: vi.fn(),
        }),
      ),
    )
    await Promise.resolve()
  })
  const nav = Array.from(host.querySelectorAll<HTMLButtonElement>('.set-nav-item')).find((button) =>
    button.textContent?.includes('AI Model'),
  )
  await click(nav!)
}

async function click(button: HTMLButtonElement): Promise<void> {
  await act(async () => {
    button.click()
    await Promise.resolve()
  })
}

async function type(input: HTMLInputElement, value: string): Promise<void> {
  const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!
  await act(async () => {
    setter.call(input, value)
    input.dispatchEvent(new Event('input', { bubbles: true }))
    await Promise.resolve()
  })
}

function buttonByText(label: string): HTMLButtonElement | undefined {
  return Array.from(host.querySelectorAll<HTMLButtonElement>('button')).find(
    (b) => b.textContent?.trim() === label,
  )
}

function modelPickerButton(): HTMLButtonElement {
  return host.querySelector<HTMLButtonElement>('.gs-dd-btn[aria-label="Model"]')!
}

async function readDropdownOptions(): Promise<
  Array<{ value: string; label: string; disabled: boolean }>
> {
  const trigger = modelPickerButton()
  await click(trigger)
  const items = Array.from(
    host.querySelectorAll<HTMLButtonElement>('.gs-dd-pop [role="option"]'),
  ).map((option) => ({
    value: option.dataset.value ?? '',
    label: option.getAttribute('aria-label') ?? option.textContent ?? '',
    disabled: option.disabled,
  }))
  await click(trigger)
  return items
}

describe('OpenAI model picker and discovery', () => {
  it('includes gpt-6.2-sol and gpt-6.2-astra in the built-in OpenAI dropdown', async () => {
    installApi(openAiSettings({ apiKey: '' }))
    await openAiPane()

    const options = await readDropdownOptions()
    const values = options.filter((o) => !o.disabled).map((o) => o.value)
    expect(values).toContain('gpt-6.2-sol')
    expect(values).toContain('gpt-6.2-astra')
    expect(values).toContain('gpt-6.1-terra')
  })

  it('refreshes models from GET /v1/models and keeps recommended separate from discovered IDs', async () => {
    nextCatalog = async () => ({
      models: ['gpt-6.2-sol', 'gpt-6.2-pro-preview', 'dall-e-3', 'gpt-6.2-pro-preview'],
      defaultModel: '',
    })
    installApi(
      openAiSettings({
        apiKey: 'sk-openai-live',
        baseUrl: 'https://proxy.example.com/v1',
      }),
    )
    await openAiPane()

    const refreshBtn = buttonByText('Refresh')
    expect(refreshBtn).toBeDefined()
    await click(refreshBtn!)

    expect(discoveryCalls).toContainEqual({
      baseUrl: 'https://proxy.example.com/v1',
      apiKey: 'sk-openai-live',
    })

    const options = await readDropdownOptions()
    const headers = options.filter((o) => o.disabled).map((o) => o.label)
    expect(headers).toEqual(['Recommended', 'Discovered'])

    const discoveredHeaderIndex = options.findIndex((o) => o.disabled && o.label === 'Discovered')
    const recommendedValues = options
      .slice(1, discoveredHeaderIndex)
      .filter((o) => !o.disabled)
      .map((o) => o.value)
    const discoveredValues = options
      .slice(discoveredHeaderIndex + 1)
      .filter((o) => !o.disabled)
      .map((o) => o.value)

    // Recommended models remain intact and are not duplicated into Discovered
    expect(recommendedValues).toContain('gpt-6.2-sol')
    expect(recommendedValues).toContain('gpt-6.2-astra')
    expect(recommendedValues).not.toContain('dall-e-3')
    expect(discoveredValues).toEqual(['gpt-6.2-pro-preview', 'dall-e-3'])
  })

  it('keeps the bundled OpenAI list when discovery fails or returns empty', async () => {
    nextCatalog = async () => ({ models: [], defaultModel: '' })
    installApi(openAiSettings({ apiKey: 'sk-offline' }))
    await openAiPane()

    const refreshBtn = buttonByText('Refresh')
    expect(refreshBtn).toBeDefined()
    await click(refreshBtn!)

    const options = await readDropdownOptions()
    expect(options.some((o) => o.disabled && o.label === 'Discovered')).toBe(false)
    const values = options.map((o) => o.value)
    expect(values).toContain('gpt-6.2-sol')
    expect(values).toContain('gpt-6.2-astra')
    expect(values).toContain('gpt-6.1-terra')
  })

  it('allows entering a GPT-6.2 model ID manually without switching providers and routes via Responses', async () => {
    installApi(openAiSettings({ apiKey: 'sk-manual' }))
    await openAiPane()

    const manualBtn = buttonByText('Enter ID')
    expect(manualBtn).toBeDefined()
    await click(manualBtn!)

    const input = host.querySelector<HTMLInputElement>('#set-ai-model')
    expect(input).not.toBeNull()
    await type(input!, 'gpt-6.2-custom-snapshot')

    const saveBtn = buttonByText('Save')!
    await click(saveBtn)

    expect(setAiSettings).toHaveBeenCalledTimes(1)
    const saved = setAiSettings.mock.calls[0]![0] as AiSettings
    expect(saved.provider).toBe('openai')
    expect(saved.providers.openai.model).toBe('gpt-6.2-custom-snapshot')
    expect(getProviderAdapter('openai').resolveEndpoint(saved.providers.openai)).toEqual({
      protocol: 'openai-responses',
      baseUrl: 'https://api.openai.com/v1',
    })
  })

  it('queries a local HTTP /v1/models stub with the configured baseUrl and API key', async () => {
    vi.useRealTimers()
    let seenAuth = ''
    let seenPath = ''
    const server = createServer((req, res) => {
      seenAuth = req.headers.authorization ?? ''
      seenPath = req.url ?? ''
      res.writeHead(200, { 'content-type': 'application/json' })
      res.end(
        JSON.stringify({
          object: 'list',
          data: [
            { id: 'gpt-6.2-sol', object: 'model' },
            { id: 'gpt-6.2-astra', object: 'model' },
            { id: 'gpt-6.2-experimental', object: 'model' },
          ],
        }),
      )
    })
    await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve))
    try {
      const { port } = server.address() as AddressInfo
      const baseUrl = `http://127.0.0.1:${port}/v1`
      const catalog = await listCustomModels(baseUrl, 'sk-local-stub')
      expect(seenPath).toBe('/v1/models')
      expect(seenAuth).toBe('Bearer sk-local-stub')
      expect(catalog.models).toEqual(['gpt-6.2-sol', 'gpt-6.2-astra', 'gpt-6.2-experimental'])
      expect(
        getProviderAdapter('openai').resolveEndpoint({
          apiKey: 'sk-local-stub',
          baseUrl,
          model: 'gpt-6.2-experimental',
        }),
      ).toEqual({
        protocol: 'openai-responses',
        baseUrl,
      })
    } finally {
      await new Promise<void>((resolve) => server.close(() => resolve()))
    }
  })

  it('skips unauthenticated auto-probe on default OpenAI URL, probes when keyed, and clears stale discovered IDs on baseUrl change', async () => {
    nextCatalog = async () => ({
      models: ['gpt-6.2-sol', 'gpt-6.2-next'],
      defaultModel: '',
    })
    installApi(openAiSettings({ apiKey: '' }))
    await openAiPane()
    await act(async () => {
      await vi.advanceTimersByTimeAsync(500)
    })
    expect(discoveryCalls).toEqual([])

    const keyInput = host.querySelector<HTMLInputElement>('#set-ai-key')!
    await type(keyInput, 'sk-keyed')
    await act(async () => {
      await vi.advanceTimersByTimeAsync(400)
    })
    expect(discoveryCalls).toEqual([{ baseUrl: 'https://api.openai.com/v1', apiKey: 'sk-keyed' }])
    let options = await readDropdownOptions()
    expect(options.map((o) => o.value)).toContain('gpt-6.2-next')

    // Changing baseUrl clears the old server's discovered list immediately while keeping bundled models
    const baseInput = host.querySelector<HTMLInputElement>('#set-ai-base-url')!
    await type(baseInput, 'https://other-proxy.example/v1')
    options = await readDropdownOptions()
    expect(options.map((o) => o.value)).not.toContain('gpt-6.2-next')
    expect(options.map((o) => o.value)).toContain('gpt-6.2-sol')
  })
})
