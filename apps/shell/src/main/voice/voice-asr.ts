import { ASR_JUNK, ASR_JUNK_SHORT, ASR_JUNK_WHOLE } from './strings-voice'

// A looping recognizer repeats one phrase; digit runs and "\u54c8\u54c8\u54c8" are single characters and stay.
const REPEAT_RE = /([\u4e00-\u9fff][^\s\uff0c,\u3001]{1,11}?)(?:[\s\uff0c,\u3001]*\1){2,}/g

/** What a recognizer returned for an utterance, without what it made up. */
export function cleanTranscript(raw: string): string {
  const text = raw.replace(REPEAT_RE, '$1').replace(/\s+/g, ' ').trim()
  if (!text) return ''
  if (ASR_JUNK.some((junk) => text.includes(junk))) return ''
  if (text.length < 16 && ASR_JUNK_SHORT.some((junk) => text.includes(junk))) return ''
  if (ASR_JUNK_WHOLE.includes(text.replace(/[\s\p{P}]/gu, ''))) return ''
  return text
}
