/**
 * The narration script of a slide: its sentences, the objects they are about and, once
 * voiced, the audio they play in. One op writes the script, the narration audio and the
 * entrances timed to it, so the three never disagree. The speaker notes are not part of it.
 */
import {
  addNarration,
  animTargets,
  applyNarrationCues,
  clearNarration,
  elementDurableId,
  getNarrationScript,
  scriptVoiced,
  setNarrationScript,
  setShowNarration,
  setSlideAdvanceTime,
  type NarrationScript,
  type NarrationCueTarget,
  type NarrationSentence,
  type OpenedPptx,
  type Slide,
  NARRATION_TONES,
  toneTag,
} from '@genoffice/pptx-engine'
import {
  coerceBytes,
  GuidedError,
  register,
  resolveAnimTarget,
  resolveSlide,
  type Op,
  type OpRecord,
} from './registry'

const NAME = 'setNarrationScript'
/** Time a slide stays after its narration, which ends in a sentence's pause. */
export const NARRATION_TAIL_MS = 100

/** A sentence as callers name it: the object by element id instead of shape id. */
export interface NarrationTargetRef {
  el: string
  /** the top-level group `el` is a member of */
  group?: string
  paragraph?: number
}

export interface NarrationSentenceRef extends Omit<NarrationSentence, 'spid' | 'also'> {
  el?: string
  group?: string
  /** the other elements of a sentence about several at once */
  also?: NarrationTargetRef[]
}

export interface NarrationScriptRef extends Omit<NarrationScript, 'sentences'> {
  sentences: NarrationSentenceRef[]
}

const finite = (v: unknown): v is number => typeof v === 'number' && Number.isFinite(v)

function sentencesOf(op: Op, slide: Slide): NarrationSentence[] {
  if (!Array.isArray(op.sentences) || op.sentences.length === 0)
    throw new GuidedError(`op "${NAME}" needs "sentences": a non-empty array of {text}, or null.`)
  return (op.sentences as unknown[]).map((raw, i): NarrationSentence => {
    const s = (typeof raw === 'string' ? { text: raw } : raw) as Record<string, unknown> | null
    if (!s || typeof s.text !== 'string' || !s.text.trim())
      throw new GuidedError(`op "${NAME}": sentences[${i}] needs "text".`)
    const out: NarrationSentence = { text: s.text.trim() }
    if (typeof s.say === 'string' && s.say.trim() && s.say.trim() !== out.text)
      out.say = s.say.trim()
    if (s.startMs != null || s.endMs != null) {
      if (!finite(s.startMs) || !finite(s.endMs) || s.startMs < 0 || s.endMs < s.startMs)
        throw new GuidedError(
          `op "${NAME}": sentences[${i}] startMs/endMs must be milliseconds with endMs >= startMs.`,
        )
      out.startMs = Math.round(s.startMs)
      out.endMs = Math.round(s.endMs)
      if (typeof s.voiced === 'string') out.voiced = s.voiced
      if (typeof s.sent === 'string') out.sent = s.sent
    }
    if (s.el != null) {
      const targetOf = (raw: unknown, at: string): NarrationCueTarget => {
        const ref = (typeof raw === 'string' ? { el: raw } : raw) as Record<string, unknown> | null
        const group = typeof ref?.group === 'string' && ref.group ? ref.group : undefined
        const target = typeof ref?.el === 'string' ? resolveAnimTarget(slide, ref.el, group) : null
        if (!target)
          throw new GuidedError(
            `op "${NAME}": ${at} ${JSON.stringify(ref?.el ?? raw)} is not an element of the slide.`,
          )
        if (ref!.paragraph == null) return { spid: target.spid }
        if (!Number.isInteger(ref!.paragraph) || (ref!.paragraph as number) < 0)
          throw new GuidedError(`op "${NAME}": ${at} paragraph must be a 0-based paragraph number.`)
        return { spid: target.spid, paragraph: ref!.paragraph as number }
      }
      if (s.action != null && s.action !== 'appear' && s.action !== 'highlight')
        throw new GuidedError(
          `op "${NAME}": sentences[${i}].action must be "appear" or "highlight".`,
        )
      Object.assign(out, targetOf(s, `sentences[${i}].el`))
      out.action = s.action === 'highlight' ? 'highlight' : 'appear'
      if (s.also != null) {
        if (!Array.isArray(s.also))
          throw new GuidedError(`op "${NAME}": sentences[${i}].also must be an array of elements.`)
        const also = s.also.map((raw, k) => targetOf(raw, `sentences[${i}].also[${k}]`))
        if (also.length) out.also = also
      }
    }
    return out
  })
}

function audioOf(op: Op): { bytes: Uint8Array; ext: string; durationMs: number } | null {
  if (op.audio == null) return null
  const audio = op.audio as Record<string, unknown>
  const bytes = coerceBytes(audio.bytes, NAME, 'audio.bytes')
  audio.bytes = bytes
  if (typeof audio.ext !== 'string' || !/^(mp3|wav|m4a)$/i.test(audio.ext))
    throw new GuidedError(`op "${NAME}": "audio.ext" must be mp3, wav or m4a.`)
  if (!finite(audio.durationMs) || audio.durationMs <= 0)
    throw new GuidedError(`op "${NAME}": "audio.durationMs" must be a positive number.`)
  return { bytes, ext: audio.ext.toLowerCase(), durationMs: Math.round(audio.durationMs) }
}

function scriptOf(op: Op, slide: Slide): NarrationScript {
  const script: NarrationScript = { sentences: sentencesOf(op, slide) }
  if (typeof op.voice === 'string' && op.voice) script.voice = op.voice
  if (typeof op.language === 'string' && op.language) script.language = op.language
  if (op.tone != null) {
    if (typeof op.tone !== 'string' || !toneTag(op.tone))
      throw new GuidedError(`op "${NAME}": "tone" must be one of ${NARRATION_TONES.join(', ')}.`)
    script.tone = op.tone
  }
  if (op.speed != null) {
    if (!finite(op.speed) || op.speed < 0.5 || op.speed > 2)
      throw new GuidedError(`op "${NAME}": "speed" must be between 0.5 and 2.`)
    script.speed = op.speed
  }
  return script
}

register({
  name: NAME,
  validate(op, ctx) {
    const { slide } = resolveSlide(ctx, op)
    if (op.sentences === null) return
    const script = scriptOf(op, slide)
    const audio = audioOf(op)
    if (audio && !scriptVoiced(script))
      throw new GuidedError(
        `op "${NAME}": with "audio", every sentence needs startMs, endMs and voiced (what was spoken).`,
      )
  },
  apply(op, ctx): OpRecord {
    const { index } = resolveSlide(ctx, op)
    const { opened } = ctx
    const before = getNarrationScript(opened, index)
    if (op.sentences === null) {
      const slide = opened.deck.slides[index]!
      setNarrationScript(opened, index, null)
      if (before) {
        applyNarrationCues(slide, { sentences: [] }, before)
        // marks still on the script: the slide's audio and advance time are the ones it wrote
        if (before.sentences.some((s) => s.voiced != null)) {
          clearNarration(opened, index)
          setSlideAdvanceTime(slide, null)
        }
      }
      return { op, before }
    }
    const script = scriptOf(op, opened.deck.slides[index]!)
    const audio = audioOf(op)
    let created: string[] | undefined
    if (audio) {
      const added = addNarration(opened, index, audio)
      if (!added) throw new GuidedError(`op "${NAME}": the narration could not be embedded.`)
      setShowNarration(opened)
      setSlideAdvanceTime(opened.deck.slides[index]!, audio.durationMs + NARRATION_TAIL_MS)
      created = [added.elementId]
    }
    if (!setNarrationScript(opened, index, script))
      throw new GuidedError(`op "${NAME}": the script could not be stored on slide ${index}.`)
    applyNarrationCues(opened.deck.slides[index]!, script, before)
    return { op, before, after: script, ...(created ? { created } : {}) }
  },
})

/**
 * The slide's narration was replaced or removed by hand: the script is no longer what the
 * audio says, so it loses its times and the entrances written from them. True when it had any.
 */
export function unvoiceNarrationScript(opened: OpenedPptx, index: number): boolean {
  const slide = opened.deck.slides[index]
  const script = getNarrationScript(opened, index)
  if (!slide || !script?.sentences.some((s) => s.voiced != null)) return false
  const sentences = script.sentences.map(
    ({ startMs: _s, endMs: _e, voiced: _v, sent: _t, ...rest }): NarrationSentence => rest,
  )
  const next = { ...script, sentences }
  setNarrationScript(opened, index, next)
  applyNarrationCues(slide, next, script)
  return true
}

/** A script with its objects named by element id, as the op takes them. */
export function narrationRefs(slide: Slide, script: NarrationScript): NarrationScriptRef {
  const targets = animTargets(slide)
  return {
    ...script,
    sentences: script.sentences.map(({ spid, paragraph, action, also, ...rest }) => {
      const refOf = (t: NarrationCueTarget): NarrationTargetRef | null => {
        const target = targets.get(t.spid)
        const el = target && (elementDurableId(target.el) ?? target.el.id)
        const top = target?.groups[0]
        return el
          ? {
              el,
              ...(top ? { group: elementDurableId(top) ?? top.id } : {}),
              ...(t.paragraph != null ? { paragraph: t.paragraph } : {}),
            }
          : null
      }
      const all = (spid != null ? [{ spid, paragraph }, ...(also ?? [])] : []).flatMap(
        (t) => refOf(t) ?? [],
      )
      const [first, ...others] = all
      if (!first) return rest
      return {
        ...rest,
        ...first,
        action: action ?? 'appear',
        ...(others.length ? { also: others } : {}),
      }
    }),
  }
}

export function readNarrationScript(
  opened: OpenedPptx,
  slideIndex: number,
): NarrationScriptRef | null {
  const script = getNarrationScript(opened, slideIndex)
  const slide = opened.deck.slides[slideIndex]
  return script && slide ? narrationRefs(slide, script) : null
}

/** The op that writes `script` (objects by shape id) to a slide, with its audio once voiced. */
export function narrationScriptOp(
  opened: OpenedPptx,
  slideIndex: number,
  script: NarrationScript,
  audio?: { bytes: Uint8Array | string; ext: string; durationMs: number },
): Op {
  const { sentences, ...settings } = narrationRefs(opened.deck.slides[slideIndex]!, script)
  return {
    op: NAME,
    target: { slide: slideIndex },
    ...settings,
    sentences,
    ...(audio ? { audio } : {}),
  }
}

/** What a slide says: the script written for it. The speaker notes are the presenter's own and are not it. */
export function slideNarrationScript(opened: OpenedPptx, index: number): NarrationScript | null {
  const stored = opened.deck.slides[index] ? getNarrationScript(opened, index) : null
  return stored?.sentences.length ? stored : null
}
