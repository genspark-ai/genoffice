import { describe, expect, it } from 'vitest'
import {
  defaultReading,
  offersDefaultReading,
} from '../src/renderer/components/phonetic-default-reading'

const MOON = '\u6708\u4eae'

describe('phonetic guide default reading', () => {
  it('reads the Han base toneless and keeps non-Han runs', async () => {
    expect(await defaultReading(MOON)).toBe('yue liang')
    expect(await defaultReading('\u9752\u53f6')).toBe('qing ye')
    expect(await defaultReading(`see ${MOON}, now`)).toBe('see yue liang, now')
  })

  it('closes the padding around fullwidth punctuation and brackets', async () => {
    expect(await defaultReading(`${MOON}\uff0c\u9752\u53f6\u3002`)).toBe(
      'yue liang\uff0c qing ye\u3002',
    )
    expect(await defaultReading(`\u300c${MOON}\u300d\u9752\u53f6`)).toBe(
      '\u300cyue liang\u300d qing ye',
    )
    expect(await defaultReading(`${MOON}\uff08\u9752\u53f6\uff09\u3001\u6708`)).toBe(
      'yue liang \uff08qing ye\uff09\u3001 yue',
    )
    expect(await defaultReading(`\u201c${MOON}\u201d\uff1f\uff01`)).toBe(
      '\u201cyue liang\u201d\uff1f\uff01',
    )
  })

  it('is offered on a Han base only', () => {
    expect(offersDefaultReading(MOON)).toBe(true)
    expect(offersDefaultReading(`see ${MOON}`)).toBe(true)
    expect(offersDefaultReading('moon')).toBe(false)
    expect(offersDefaultReading('\u3001\u3002\u300c\u300d')).toBe(false)
  })

  it('is not offered on Japanese text, kana alone or beside kanji', () => {
    expect(offersDefaultReading('\u3072\u3089\u304c\u306a')).toBe(false)
    expect(offersDefaultReading('\u30ab\u30bf\u30ab\u30ca')).toBe(false)
    expect(offersDefaultReading('\u6708\u304c\u304d\u308c\u3044')).toBe(false)
  })
})
