/**
 * `slides narrate`: the script of each slide,
 * voiced sentence by sentence and written back as narration audio, timings and captions.
 */
import { mkdtempSync, readFileSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import {
  buildSrt,
  estimateSpeechMs,
  getNarrationScript,
  getSlideNotes,
  setNarrationScript,
  splitSentences,
  getSlideAdvanceTime,
  narrationAudio,
  NARRATION_OWN_VOICE,
  scriptVoiced,
  sentenceStale,
  voiceNarrationScript,
  type OpenedPptx,
  type SpeechSynth,
  type VoiceSettings,
} from '@genoffice/pptx-engine'
import {
  NARRATION_TAIL_MS,
  narrationScriptOp,
  runTxn,
  slideNarrationScript,
} from '@genoffice/pptx-ops'

export interface NarrateSlide {
  slide: number
  sentences: number
  /** Sentences sent to the voice service in this run */
  voiced: number
  durationMs: number
  skipped?: 'no_script'
}

export const slideScript = slideNarrationScript

/** Slides with speaker notes and no script take the notes as their script, sentence by sentence. */
export function scriptsFromNotes(opened: OpenedPptx, only: number | undefined): void {
  opened.deck.slides.forEach((slide, i) => {
    if ((only !== undefined && only !== i) || slideScript(opened, i)) return
    const sentences = splitSentences(getSlideNotes(opened.archive, slide.path).trim())
    if (sentences.length)
      setNarrationScript(opened, i, { sentences: sentences.map((text) => ({ text })) })
  })
}

export interface NarratePlan {
  slides: Array<{ slide: number; sentences: number; stale: number; estimatedMs: number }>
  characters: number
}

/** What a run would voice, without calling the service. */
export function planNarration(
  opened: OpenedPptx,
  only: number | undefined,
  all: boolean,
): NarratePlan {
  const slides: NarratePlan['slides'] = []
  let characters = 0
  opened.deck.slides.forEach((_, i) => {
    if (only !== undefined && only !== i) return
    const script = slideScript(opened, i)
    if (!script) return
    const stale = script.sentences.filter((s) => all || sentenceStale(s))
    for (const s of stale) characters += (s.say ?? s.text).length
    slides.push({
      slide: i,
      sentences: script.sentences.length,
      stale: stale.length,
      estimatedMs: script.sentences.reduce((n, s) => n + estimateSpeechMs(s.text, script.speed), 0),
    })
  })
  return { slides, characters }
}

export async function narrateDeck(
  opened: OpenedPptx,
  settings: VoiceSettings,
  synth: SpeechSynth,
  opts: { slide?: number; all?: boolean; onProgress?: (line: string) => void } = {},
): Promise<NarrateSlide[]> {
  const out: NarrateSlide[] = []
  for (let i = 0; i < opened.deck.slides.length; i++) {
    if (opts.slide !== undefined && opts.slide !== i) continue
    const script = slideScript(opened, i)
    if (!script) {
      out.push({ slide: i, sentences: 0, voiced: 0, durationMs: 0, skipped: 'no_script' })
      continue
    }
    const voice: VoiceSettings = {
      voice: settings.voice ?? script.voice,
      language: settings.language ?? script.language,
      speed: settings.speed ?? script.speed,
    }
    const current = narrationAudio(opened, i)
    if (!opts.all && scriptVoiced(script) && current) {
      out.push({
        slide: i,
        sentences: script.sentences.length,
        voiced: 0,
        durationMs: script.sentences.at(-1)!.endMs!,
      })
      continue
    }
    const voiced = await voiceNarrationScript(script, voice, synth, {
      current: current?.ext === 'mp3' ? current.bytes : null,
      all: opts.all,
      onProgress: (done, total) =>
        opts.onProgress?.(`slide ${i}: ${done}/${total} sentence(s) voiced`),
    })
    const r = runTxn(opened, {
      ops: [narrationScriptOp(opened, i, voiced.script, voiced.audio)],
    })
    if (!r.applied) throw new Error(r.failures?.[0]?.error ?? `slide ${i}: narration not written`)
    out.push({
      slide: i,
      sentences: voiced.script.sentences.length,
      voiced: voiced.synthesized,
      durationMs: voiced.audio.durationMs,
    })
  }
  return out
}

/** Captions of the deck as a slide show plays it: each slide for its advance time. */
export function deckSrt(opened: OpenedPptx): string {
  let offsetMs = 0
  return buildSrt(
    opened.deck.slides.map((slide, i) => {
      const script = getNarrationScript(opened, i)
      const entry = { offsetMs, script }
      const end = script?.sentences.at(-1)?.endMs
      offsetMs += getSlideAdvanceTime(slide) ?? (end != null ? end + NARRATION_TAIL_MS : 5000)
      return entry
    }),
  )
}

/**
 * A synth over the Genspark voice service: one temp file per sentence, removed after. A script
 * in the user's own voice is spoken by `own`.
 */
export function gskSynth(
  speak: (o: {
    text: string
    outputPath: string
    voice?: string
    language?: string
    speed?: number
  }) => Promise<{ path: string }>,
  own: (text: string, speed: number | undefined, signal?: AbortSignal) => Promise<Uint8Array>,
): { synth: SpeechSynth; dispose: () => void } {
  const dir = mkdtempSync(join(tmpdir(), 'genoffice-narrate-'))
  let n = 0
  return {
    synth: async (text, settings, signal) => {
      if (settings.voice === NARRATION_OWN_VOICE) return own(text, settings.speed, signal)
      const { path } = await speak({ text, outputPath: join(dir, `s${n++}.mp3`), ...settings })
      return new Uint8Array(readFileSync(path))
    },
    dispose: () => rmSync(dir, { recursive: true, force: true }),
  }
}
