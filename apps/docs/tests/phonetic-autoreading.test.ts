/** Default reading (#13's phonetic guide, pinyin-pro cut): the exact call the
    dialog makes — toneless, non-Han runs kept, the library's space padding
    around non-Han runs pulled off — so the ruby fills the way Word's own
    default does. Runs against the optional dictionary dep; CI installs it
    via apps/docs package.json. */
import { describe, expect, it } from 'vitest'

describe('phonetic guide default reading', () => {
  it('reads the Han base toneless and keeps non-Han runs', async () => {
    const { pinyin } = await import('pinyin-pro')
    const call = (text: string): string =>
      pinyin(text, { toneType: 'none', nonZh: 'consecutive', type: 'string' })
        .replace(/\s+([,.!?;:])/g, '$1')
        .replace(/ {2,}/g, ' ')
        .trim()
    expect(call('月亮')).toBe('yue liang')
    expect(call('青叶')).toBe('qing ye')
    // Latin runs and punctuation pass through with the padding pulled off
    expect(call('see 月亮, now')).toBe('see yue liang, now')
  })
})
