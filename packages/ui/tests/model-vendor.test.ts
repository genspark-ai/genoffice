import { describe, expect, it } from 'vitest'
import { modelVendorLogoId } from '../src/model-vendor'

describe('modelVendorLogoId', () => {
  it('reads the vendor off the model name', () => {
    expect(modelVendorLogoId('claude-opus-5-5')).toBe('anthropic')
    expect(modelVendorLogoId('gpt-6-astra')).toBe('openai')
    expect(modelVendorLogoId('o3-mini')).toBe('openai')
    expect(modelVendorLogoId('deep-seek-v4.1-flash')).toBe('deepseek')
    expect(modelVendorLogoId('deepseek-chat')).toBe('deepseek')
    expect(modelVendorLogoId('gemini-3-pro')).toBe('gemini')
    expect(modelVendorLogoId('Kimi-K3')).toBe('kimi')
  })

  it('looks past an aggregator prefix', () => {
    expect(modelVendorLogoId('anthropic/claude-sonnet-4-6')).toBe('anthropic')
    expect(modelVendorLogoId('openai/gpt-5.6-luna')).toBe('openai')
  })

  it('gives no vendor for a name it does not know', () => {
    expect(modelVendorLogoId('')).toBeUndefined()
    expect(modelVendorLogoId('my-local-model')).toBeUndefined()
    expect(modelVendorLogoId('opus')).toBeUndefined()
  })
})
