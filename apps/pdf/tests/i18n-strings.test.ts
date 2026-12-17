import { describe, expect, it } from 'vitest'
import { strings } from '../src/renderer/i18n/strings'

const en = strings.en as Record<string, string>

describe('PDF UI strings', () => {
  it('ships English only', () => {
    expect(Object.keys(strings)).toEqual(['en'])
  })

  it('has no empty label', () => {
    for (const [key, value] of Object.entries(en)) {
      expect(typeof value, key).toBe('string')
      expect(value.trim().length, `${key} is empty`).toBeGreaterThan(0)
    }
  })
})
