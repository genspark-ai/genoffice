/**
 * The narration script as data: its shape and what can be told from the text alone. No
 * package access, so the renderer reads it too.
 */

export type NarrationCueAction = 'appear' | 'highlight'

/** An object a sentence is about (`<p:cNvPr id>`), and one paragraph of it */
export interface NarrationCueTarget {
  spid: number
  paragraph?: number
}

export interface NarrationSentence {
  /** The sentence as written: the caption, and what is spoken unless `say` differs */
  text: string
  /** How to pronounce it, when the written form would be read wrong */
  say?: string
  /** Where the sentence sits in the slide's narration audio; none until it is voiced */
  startMs?: number
  endMs?: number
  /** What was spoken for the timing above; differs from the text once the sentence is edited */
  voiced?: string
  /** What the voice was sent for it, where that is not `voiced` letter for letter */
  sent?: string
  /** The object the sentence is about (`<p:cNvPr id>`), and one paragraph of it */
  spid?: number
  paragraph?: number
  action?: NarrationCueAction
  /** The other objects of a sentence about several at once; they take its action */
  also?: NarrationCueTarget[]
}

/** Every object the sentence is about, the first one first. */
export const sentenceTargets = (s: NarrationSentence): NarrationCueTarget[] =>
  s.spid == null
    ? []
    : [
        { spid: s.spid, ...(s.paragraph != null ? { paragraph: s.paragraph } : {}) },
        ...(s.also ?? []),
      ]

/** The ways of speaking a talk can ask of a voice of the service, as the service names them */
export const NARRATION_TONES = [
  'excited',
  'confident',
  'happy',
  'curious',
  'reassuring',
  'thoughtful',
  'serious',
] as const

/** What a sentence is sent with so that the voice speaks it in `tone`; '' for a tone the service has none for. */
export const toneTag = (tone: string | undefined): string =>
  (NARRATION_TONES as readonly string[]).includes(tone ?? '') ? `[${tone}] ` : ''

export interface NarrationScript {
  voice?: string
  /** How the talk is spoken, chosen when it was written: one of NARRATION_TONES */
  tone?: string
  language?: string
  speed?: number
  sentences: NarrationSentence[]
}

/** Names the voice of whoever voices the script, where a voice of the service is otherwise named. */
export const NARRATION_OWN_VOICE = 'own-voice'

/** A person's own voice speaks in a narrower range of speeds than the voices of the service. */
export const OWN_VOICE_SPEED = { min: 0.7, max: 1.2 } as const

/** The speed `voice` speaks at when asked for `speed`. */
export const voiceSpeed = (voice: string | undefined, speed: number | undefined): number =>
  voice === NARRATION_OWN_VOICE
    ? Math.min(OWN_VOICE_SPEED.max, Math.max(OWN_VOICE_SPEED.min, speed ?? 1))
    : (speed ?? 1)

export const spokenText = (s: NarrationSentence): string => (s.say?.trim() ? s.say : s.text)

const MARKS = /(?<=[A-Za-z])[\u0300-\u036f]+/g

/** Whether a script is in English: only by the language it states. */
export const narrationInEnglish = (language?: string): boolean => /^en/i.test(language ?? '')

/** The text sent to the voice. In English an accented letter makes the voice spell the word out, so its mark is left off. */
export const speakable = (text: string, english: boolean): string =>
  english ? text.normalize('NFD').replace(MARKS, '').normalize('NFC') : text

/** Whether the audio no longer says what the sentence says. */
export const sentenceStale = (s: NarrationSentence): boolean =>
  s.startMs == null || s.endMs == null || s.voiced !== spokenText(s)

/** Whether the sentence's audio is what the voice would be sent for it now. */
export const sentenceSaid = (s: NarrationSentence, english: boolean, tag = ''): boolean =>
  !sentenceStale(s) && (s.sent ?? s.voiced) === tag + speakable(spokenText(s), english)

/** The sentence under a newly stated language: it loses its audio where the voice would now be sent something else. */
export function sentenceIn(s: NarrationSentence, english: boolean, tag = ''): NarrationSentence {
  if (sentenceStale(s) || sentenceSaid(s, english, tag)) return s
  const { startMs: _s, endMs: _e, voiced: _v, sent: _t, ...rest } = s
  return rest
}

/** Whether the audio says the script as it stands: every sentence voiced, in order, end to end. */
export const scriptVoiced = (script: NarrationScript): boolean =>
  script.sentences.length > 0 &&
  script.sentences.every(
    (s, i) => !sentenceStale(s) && s.startMs === (i ? script.sentences[i - 1]!.endMs : 0),
  )

const CJK_END = /[\u3000-\u303f\u3040-\u30ff\u3400-\u9fff\uff00-\uffef]$/

/** The script as running text (the slide's speaker notes): sentences in Latin script are spaced apart. */
export const scriptText = (script: NarrationScript): string =>
  script.sentences.reduce(
    (text, s) => text + (text && !CJK_END.test(text) ? ' ' : '') + s.text.trim(),
    '',
  )

const SENTENCE_END = /[。！？!?；;…]+["”’')）」』]*|\.+["”’')）]*(?=\s|$)|\n+/g

/** Splits a text into sentences, each keeping its closing punctuation. */
export function splitSentences(text: string): string[] {
  const out: string[] = []
  let at = 0
  for (const m of text.matchAll(SENTENCE_END)) {
    const end = m.index + m[0].length
    const piece = text.slice(at, end).trim()
    if (piece) out.push(piece)
    at = end
  }
  const rest = text.slice(at).trim()
  if (rest) out.push(rest)
  return out
}

const CJK = /[\u3040-\u30ff\u3400-\u9fff\uac00-\ud7af]/g

/** Rough speaking time of a text at normal speed: for a script that has not been voiced yet. */
export function estimateSpeechMs(text: string, speed = 1): number {
  const cjk = text.match(CJK)?.length ?? 0
  const words = text.replace(CJK, ' ').match(/[\p{L}\p{N}]+/gu)?.length ?? 0
  const pauses = text.match(/[，,、。！？!?；;：:.]/g)?.length ?? 0
  return Math.round((cjk * 230 + words * 380 + pauses * 180) / Math.max(0.1, speed))
}

function srtTime(ms: number): string {
  const t = Math.max(0, Math.round(ms))
  const p = (n: number, w = 2): string => String(n).padStart(w, '0')
  return `${p(Math.floor(t / 3600000))}:${p(Math.floor(t / 60000) % 60)}:${p(Math.floor(t / 1000) % 60)},${p(t % 1000, 3)}`
}

/** Captions of a whole show: each slide's voiced sentences, shifted to where the slide starts. */
export function buildSrt(
  slides: ReadonlyArray<{ offsetMs: number; script: NarrationScript | null }>,
): string {
  const cues: string[] = []
  for (const { offsetMs, script } of slides) {
    for (const s of script?.sentences ?? []) {
      if (s.startMs == null || s.endMs == null) continue
      cues.push(
        `${cues.length + 1}\n${srtTime(offsetMs + s.startMs)} --> ${srtTime(offsetMs + s.endMs)}\n${s.text}\n`,
      )
    }
  }
  return cues.join('\n')
}
