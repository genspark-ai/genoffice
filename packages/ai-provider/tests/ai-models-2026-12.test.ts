import { describe, expect, it } from 'vitest'
import { AI_PROVIDER_ADAPTERS, modelLacksVision } from '../src/registry'
import { AI_PROVIDERS, resolveAiSettings } from '../src/providers'
import type { AiProviderConfig, AiProviderId } from '../src/types'

function meta(id: AiProviderId) {
  return AI_PROVIDERS.find((provider) => provider.id === id)!
}

function config(model: string, baseUrl?: string): AiProviderConfig {
  return { apiKey: 'k', model, baseUrl }
}

describe('December 2026 model lineup', () => {
  it('lists the Hy4 generation on the Hunyuan provider', () => {
    const hunyuan = meta('hunyuan')
    expect(hunyuan.models).toContain('hy4')
    expect(hunyuan.models).toContain('hy4-flash')
    expect(hunyuan.defaultModel).toBe('hy4')
  })

  it('lists the Ling 3.x generation and drops the retired 2.6 ids', () => {
    const ling = meta('ling')
    expect(ling.models).toContain('Ling-3.3-flash')
    expect(ling.models).toContain('Ling-3.2-flash')
    expect(ling.models).toContain('Ling-3.1-flash')
    expect(ling.models).toContain('Ling-3.2-air')
    expect(ling.models).not.toContain('Ling-2.6-1T')
    expect(ling.models).not.toContain('Ring-2.6-1T')
    expect(ling.models).not.toContain('Ling-2.6-flash')
    // both stop serving on 2026-12-31 00:00 Beijing time
    expect(ling.models).not.toContain('Ling-3.0-flash')
    expect(ling.models).not.toContain('Ling-3.0-flash-VL')
    expect(ling.defaultModel).toBe('Ling-3.2-flash')
  })

  it('keeps Kimi K3.2 Flash off the direct API until Moonshot opens it', () => {
    // the open platform answers "contact sales for access" for kimi-k3.2-flash
    expect(meta('kimi').models).not.toContain('kimi-k3.2-flash')
    expect(meta('kimi').models).toContain('kimi-k3.1-pro')
  })

  it('moves a stored retired Ling selection to the successor', () => {
    const defaults = Object.fromEntries(
      AI_PROVIDERS.map((provider) => [provider.id, { apiKey: '', model: provider.defaultModel }]),
    ) as never
    const migrated = (model: string) =>
      resolveAiSettings({ provider: 'ling', providers: { ling: { apiKey: 'k', model } } }, defaults)
        .providers.ling?.model
    expect(migrated('Ling-3.0-flash')).toBe('Ling-3.2-flash')
    expect(migrated('Ling-3.0-flash-VL')).toBe('Ling-3.2-flash')
    expect(migrated('Ling-2.6-1T')).toBe('Ling-3.1-flash')
    expect(migrated('Ring-2.6-1T')).toBe('Ling-3.1-flash')
    expect(migrated('Ling-2.6-flash')).toBe('Ling-3.1-flash')
  })

  it('treats Ling 3.2/3.3 flash as multimodal but Ling 3.1 flash as text-only', () => {
    expect(modelLacksVision('Ling-3.3-flash')).toBe(false)
    expect(modelLacksVision('Ling-3.2-flash')).toBe(false)
    expect(modelLacksVision('Ling-3.1-flash')).toBe(true)
    expect(modelLacksVision('Ling-3.2-air')).toBe(false)
    expect(modelLacksVision('Ling-3.0-tiny')).toBe(true)
    expect(modelLacksVision('Ling-3.0-flash-VL')).toBe(false)
  })
})

describe('OpenDesign provider', () => {
  it('is registered with its own meta and an adapter', () => {
    const opendesign = meta('opendesign')
    expect(opendesign.label).toBe('OpenDesign')
    expect(AI_PROVIDER_ADAPTERS.opendesign.meta).toBe(opendesign)
    expect(opendesign.defaultModel).toBe('kimi-k3.1-pro')
    expect(opendesign.models).toContain('kimi-k3.1-pro')
    expect(opendesign.models).toContain('deepseek-v4.1-flash')
    expect(opendesign.models).toContain('glm-5.4')
    expect(opendesign.models).toContain('hy4')
    expect(opendesign.models).toContain('minimax-m4')
    expect(opendesign.models).toContain('qwen4-max')
  })

  it('routes chat-completions under /v1 and keeps Kimi on the fixed-sampling rule', () => {
    const resolve = (model: string) =>
      AI_PROVIDER_ADAPTERS.opendesign.resolveEndpoint(config(model))
    expect(resolve('deepseek-v4-pro')).toEqual({
      protocol: 'openai-compatible',
      baseUrl: 'https://amr-link.open-design.ai/v1',
    })
    // Kimi fixes sampling, so the temperature field is dropped
    expect(resolve('kimi-k3.1-pro')).toEqual({
      protocol: 'openai-compatible',
      baseUrl: 'https://amr-link.open-design.ai/v1',
      omitTemperature: true,
    })
  })

  it('routes a Claude id onto the Anthropic Messages root', () => {
    const resolve = (model: string) =>
      AI_PROVIDER_ADAPTERS.opendesign.resolveEndpoint(config(model))
    expect(resolve('claude-opus-5-6')).toEqual({
      protocol: 'anthropic',
      baseUrl: 'https://amr-link.open-design.ai',
    })
    // the router has no Gemini-native route, so a Gemini id falls through to
    // chat-completions; the Gemini 3 family fixes its sampling, so the
    // temperature field is dropped
    expect(resolve('gemini-3.8-flash')).toEqual({
      protocol: 'openai-compatible',
      baseUrl: 'https://amr-link.open-design.ai/v1',
      omitTemperature: true,
    })
  })

  it('honors a stored base URL on either host', () => {
    const resolve = (baseUrl: string) =>
      AI_PROVIDER_ADAPTERS.opendesign.resolveEndpoint(config('deepseek-v4-pro', baseUrl))
    expect(resolve('https://api.opendesign.cn/v1').baseUrl).toBe('https://api.opendesign.cn/v1')
  })
})
