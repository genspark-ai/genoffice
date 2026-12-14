// marks that sit against the word before them, and brackets that sit against the word inside
const TRAILING =
  /\s+([,.!?;:\uff0c\u3002\u3001\uff1b\uff1a\uff1f\uff01\u2026\uff09\u300d\u300f\u300b\u3009\u3011\u3015\u201d\u2019])/g
const OPENING = /([\uff08\u300c\u300e\u300a\u3008\u3010\u3014\u201c\u2018])\s+/g

const HAN = /\p{Script=Han}/u
const KANA = /[\p{Script=Hiragana}\p{Script=Katakana}]/u

// kana beside the ideographs marks the base as Japanese, where pinyin is the wrong reading
export function offersDefaultReading(base: string): boolean {
  return HAN.test(base) && !KANA.test(base)
}

export async function defaultReading(base: string): Promise<string> {
  const { pinyin } = await import('pinyin-pro')
  // non-Han runs come back space-padded, which leaves a gap around punctuation
  return pinyin(base, { toneType: 'none', nonZh: 'consecutive', type: 'string' })
    .replace(TRAILING, '$1')
    .replace(OPENING, '$1')
    .replace(/ {2,}/g, ' ')
    .trim()
}
