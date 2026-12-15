/**
 * @vitest-environment jsdom
 */
import { act, createElement } from 'react'
import { createRoot } from 'react-dom/client'
import type { Root } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { defaultAiSettings } from '@onedesk/ai-provider'
import type { AiSettings } from '@onedesk/ai-provider'
import type { HomeApi } from '../src/shared/home-api'
import { LocaleProvider } from '../src/renderer/src/locale'
import { SettingsModal } from '../src/renderer/src/SettingsModal'

/**
 * Two contracts of the settings → AI model pane, pinned in the real modal:
 *
 *   1. 思考强度 renders directly AFTER its provider's 模型 field (on a
 *      user-hosted endpoint that is after Base URL too) — not before the
 *      credential fields the way it used to sit.
 *   2. A transport-level connection-test failure ('TypeError: fetch failed')
 *      reads as bare app breakage; the pane swaps it for the localized network
 *      hint, while a server answer (HTTP 4xx…) still shows verbatim.
 */

const actEnvironment = globalThis as typeof globalThis & { IS_REACT_ACT_ENVIRONMENT?: boolean }
actEnvironment.IS_REACT_ACT_ENVIRONMENT = true

let host: HTMLDivElement
let root: Root
/** what the mocked connection test resolves with */
let testResult: { ok: boolean; error?: string }
let testAiSettings: ReturnType<typeof vi.fn>

beforeEach(() => {
  testResult = { ok: true }
  testAiSettings = vi.fn(async () => testResult)
  host = document.createElement('div')
  document.body.append(host)
  root = createRoot(host)
})

afterEach(() => {
  act(() => root.unmount())
  host.remove()
})

function installApi(settings: AiSettings): void {
  window.aiOffice = {
    getTheme: async () => 'system',
    getDefaultSaveDir: async () => '',
    getAiPanelPrefs: async () => ({ fontSize: 'medium', customFontSize: 14, spellcheck: true }),
    setAiPanelPrefs: async (patch: unknown) => patch,
    getUpdateChannel: async () => 'stable',
    getAppVersion: async () => '1.0.0',
    githubStars: async () => null,
    getAiProviders: () => [
      {
        id: 'onedesk',
        label: 'OneDesk',
        models: [],
        defaultModel: '',
        keyPlaceholder: 'k',
        defaultBaseUrl: '',
      },
      {
        id: 'openai',
        label: 'OpenAI',
        models: [],
        defaultModel: 'gpt-5',
        keyPlaceholder: 'API Key',
        defaultBaseUrl: '',
      },
      {
        id: 'custom',
        label: 'Custom',
        models: [],
        defaultModel: '',
        keyPlaceholder: 'API Key',
        needsBaseUrl: true,
        defaultBaseUrl: '',
      },
    ],
    getAiSettings: async () => settings,
    setAiSettings: async (next: AiSettings) => next,
    testAiSettings,
    getCustomModels: async () => ({ models: [], defaultModel: '' }),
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

/** flush pending promise callbacks the way a user would observe them */
async function flush(): Promise<void> {
  await act(async () => {
    for (let i = 0; i < 6; i++) await Promise.resolve()
  })
}

/** the visible labels of the model pane's fields, in DOM order */
function fieldOrder(): string[] {
  return Array.from(host.querySelectorAll('.set-body .set-field label')).map(
    (label) => label.textContent ?? '',
  )
}

function customSettings(): AiSettings {
  const settings = defaultAiSettings()
  settings.provider = 'custom'
  settings.providers.custom = {
    apiKey: 'sk-live',
    model: 'Qwen4-35B-A3B',
    baseUrl: 'http://192.168.1.130:4000/v1',
  }
  settings.customEndpoints = [
    {
      id: 'ep-litellm',
      name: 'LiteLLM',
      baseUrl: 'http://192.168.1.130:4000/v1',
      apiKey: 'sk-live',
      model: 'Qwen4-35B-A3B',
    },
  ]
  settings.customEndpoint = 'ep-litellm'
  return settings
}

describe('思考强度 placement', () => {
  it('sits after Model on a user-hosted endpoint, before API protocol', async () => {
    installApi(customSettings())
    await openAiPane()
    const order = fieldOrder()
    const modelAt = order.indexOf('Model')
    const thinkingAt = order.indexOf('Thinking effort')
    const protocolAt = order.indexOf('API protocol')
    const keyAt = order.indexOf('API Key')
    expect(thinkingAt, 'the field renders for this family').toBeGreaterThan(-1)
    expect(modelAt).toBeGreaterThan(-1)
    // the regression: it used to sit right after Name, before the credentials
    expect(thinkingAt).toBeGreaterThan(keyAt)
    expect(thinkingAt).toBeGreaterThan(modelAt)
    // and it stays inside the endpoint card, before the protocol switch
    expect(protocolAt).toBeGreaterThan(-1)
    expect(thinkingAt).toBeLessThan(protocolAt)
  })

  it('stays directly after Model for a shipped provider', async () => {
    const settings = defaultAiSettings()
    settings.provider = 'openai'
    settings.providers.openai = { apiKey: 'sk-x', model: 'gpt-5' }
    installApi(settings)
    await openAiPane()
    const order = fieldOrder()
    const modelAt = order.indexOf('Model')
    const thinkingAt = order.indexOf('Thinking effort')
    const keyAt = order.indexOf('API Key')
    expect(modelAt).toBeGreaterThan(-1)
    expect(thinkingAt).toBeGreaterThan(modelAt)
    expect(thinkingAt).toBeLessThan(keyAt)
  })
})

describe('connection-test error surface', () => {
  it('shows the localized network hint for a transport-level failure', async () => {
    testResult = { ok: false, error: 'TypeError: fetch failed' }
    installApi(customSettings())
    await openAiPane()
    const testButton = host.querySelectorAll<HTMLButtonElement>('.set-pane-actions button')[0]
    await click(testButton)
    await flush()
    const pill = host.querySelector('.set-ai-status.err')
    expect(pill, 'an error pill is shown').not.toBeNull()
    expect(pill!.textContent).toContain('Cannot reach the AI service')
    expect(pill!.textContent).not.toContain('TypeError')
    expect(testAiSettings).toHaveBeenCalled()
  })

  it('shows a server answer verbatim', async () => {
    testResult = { ok: false, error: 'HTTP 401: invalid api key' }
    installApi(customSettings())
    await openAiPane()
    const testButton = host.querySelectorAll<HTMLButtonElement>('.set-pane-actions button')[0]
    await click(testButton)
    await flush()
    const pill = host.querySelector('.set-ai-status.err')
    expect(pill).not.toBeNull()
    expect(pill!.textContent).toContain('HTTP 401: invalid api key')
  })
})
