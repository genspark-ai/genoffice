import { describe, expect, it } from 'vitest'
import { modelLacksVision } from '../src/registry'
import { AI_PROVIDERS, resolveAiSettings } from '../src/providers'
import type { AiProviderId } from '../src/types'

function meta(id: AiProviderId) {
  return AI_PROVIDERS.find((provider) => provider.id === id)!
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
