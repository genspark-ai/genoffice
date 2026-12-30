/**
 * Narration script of a slide for the renderer: read with objects named by element id,
 * written through the `setNarrationScript` op, voiced sentence by sentence with the
 * Genspark voice service or in the user's own voice.
 */
import { mkdtemp, readFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { app, webContents, type IpcMain } from 'electron'
import {
  gskApiKey,
  gskSpeech,
  gskSpeechVoices,
  hasGskAuth,
  onOwnVoiceChange,
  OWN_VOICE_FILE,
  OwnVoiceLostError,
  ownVoiceStatus,
  readOwnVoice,
  speakInOwnVoice,
} from '@genoffice/ai-search'
import { hasSettingsInvoker, openSettings, reportUsage } from '@genoffice/electron-utils'
import {
  animTargets,
  elementSpid,
  getNarrationScript,
  narrationAudio,
  NARRATION_OWN_VOICE,
  parseMp3,
  mp3DurationMs,
  scriptVoiced,
  narrationInEnglish,
  sentenceIn,
  sentenceStale,
  sentenceTargets,
  toneTag,
  voiceNarrationScript,
  voiceSpeed,
  type SpeechLevel,
  type SpeechMeasure,
  type NarrationScript,
  type NarrationCueTarget,
  type NarrationSentence,
  type Slide,
  type SlideElement,
  type SpeechSynth,
} from '@genoffice/pptx-engine'
import {
  narrationScriptOp,
  slideNarrationScript,
  type Op,
  type TxnRequest,
  type TxnResult,
} from '@genoffice/pptx-ops'
import type {
  NarrationEdit,
  NarrationOwnVoice,
  NarrationOverview,
  NarrationProgress,
  NarrationView,
  NarrationVoice,
  NarrationVoiceOp,
  NarrationVoiceResult,
} from '../shared/ipc'
import { voiceSampleText } from '../shared/voice-sample'
import type { RenderSlide } from '@genoffice/pptx-render'
import { rebuildSlide, sessions, type Session } from './session-state'

const OWN_VOICE_TIMEOUT_MS = 120_000

type SessionTxn = (session: Session, req: TxnRequest) => TxnResult | null

function spidOf(slide: Slide, sourceId: string): number | null {
  const walk = (els: SlideElement[], top: boolean): number | null => {
    for (const el of els) {
      if (el.id === sourceId) {
        const spid = top ? elementSpid(el) : Number(el.nvId ?? NaN)
        return spid != null && Number.isFinite(spid) ? spid : null
      }
      if (el.type === 'group') {
        const below = walk(el.children, false)
        if (below != null) return below
      }
    }
    return null
  }
  return walk(slide.elements, true)
}

function audioMs(session: Session, index: number): number | null {
  const audio = narrationAudio(session.opened, index)
  if (!audio) return null
  const mp3 = audio.ext === 'mp3' ? parseMp3(audio.bytes) : null
  return mp3 ? mp3DurationMs(mp3) : 0
}

function viewOf(session: Session, index: number): NarrationView | null {
  const slide = session.opened.deck.slides[index]
  const script = slide && slideNarrationScript(session.opened, index)
  if (!slide || !script) return null
  const targets = animTargets(slide)
  const ms = audioMs(session, index)
  return {
    ...(script.voice ? { voice: script.voice } : {}),
    ...(script.language ? { language: script.language } : {}),
    ...(script.speed ? { speed: script.speed } : {}),
    stored: !!getNarrationScript(session.opened, index),
    audioMs: ms,
    voiced: ms != null && scriptVoiced(script),
    sentences: script.sentences.map((s) => {
      const [first, ...others] = sentenceTargets(s).flatMap((t) => {
        const target = targets.get(t.spid)
        return target
          ? [
              {
                sourceId: target.el.id,
                targetName: target.el.name ?? '',
                ...(t.paragraph != null ? { paragraph: t.paragraph } : {}),
              },
            ]
          : []
      })
      return {
        text: s.text,
        ...(s.say ? { say: s.say } : {}),
        ...(s.startMs != null && s.endMs != null ? { startMs: s.startMs, endMs: s.endMs } : {}),
        stale: ms == null || sentenceStale(s),
        ...(first
          ? { ...first, action: s.action ?? 'appear', ...(others.length ? { also: others } : {}) }
          : {}),
      }
    }),
  }
}

/** The edit as a script: a sentence whose words stand keeps the place it has in the audio. */
function scriptOf(session: Session, edit: NarrationEdit): NarrationScript | null {
  const slide = session.opened.deck.slides[edit.slideIndex]
  if (!slide || !edit.sentences) return null
  const stored = slideNarrationScript(session.opened, edit.slideIndex)
  const tone = edit.tone ?? stored?.tone
  const kept = new Map<string, NarrationSentence[]>()
  // audio spoken in another tone is not the sentence as the talk now says it
  if (tone === stored?.tone)
    for (const s of stored?.sentences ?? []) kept.set(s.text, [...(kept.get(s.text) ?? []), s])
  const sentences = edit.sentences.flatMap((s): NarrationSentence[] => {
    const text = s.text.trim()
    if (!text) return []
    const old = kept.get(text)?.shift()
    const [first, ...others] = (
      s.sourceId ? [{ sourceId: s.sourceId, paragraph: s.paragraph }, ...(s.also ?? [])] : []
    ).flatMap((t): NarrationCueTarget[] => {
      const spid = spidOf(slide, t.sourceId)
      return spid == null
        ? []
        : [{ spid, ...(t.paragraph != null ? { paragraph: t.paragraph } : {}) }]
    })
    const say = s.say?.trim()
    return [
      {
        text,
        ...(say && say !== text ? { say } : {}),
        ...(old?.startMs != null && old.endMs != null && old.voiced != null
          ? {
              startMs: old.startMs,
              endMs: old.endMs,
              voiced: old.voiced,
              ...(old.sent != null ? { sent: old.sent } : {}),
            }
          : {}),
        ...(first
          ? {
              ...first,
              action: s.action === 'highlight' ? 'highlight' : 'appear',
              ...(others.length ? { also: others } : {}),
            }
          : {}),
      },
    ]
  })
  if (!sentences.length) return null
  const { voice, speed } = stored ?? {}
  const language = edit.language ?? stored?.language
  const english = narrationInEnglish(language)
  const restated = (language ?? '') !== (stored?.language ?? '')
  const tag = voice === NARRATION_OWN_VOICE ? '' : toneTag(tone)
  return {
    ...(tone ? { tone } : {}),
    ...(voice ? { voice } : {}),
    ...(language ? { language } : {}),
    ...(speed ? { speed } : {}),
    sentences: restated ? sentences.map((s) => sentenceIn(s, english, tag)) : sentences,
  }
}

const deck = (session: Session): RenderSlide[] =>
  session.opened.deck.slides.flatMap((_, i) => rebuildSlide(session, i) ?? [])

const LEVEL_TIMEOUT_MS = 15_000

const mp3DataUrl = (bytes: Uint8Array): string =>
  `data:audio/mpeg;base64,${Buffer.from(bytes).toString('base64')}`

export function registerNarrationIpc(ipcMain: IpcMain, sessionTxn: SessionTxn): void {
  ipcMain.on('slides:video-generate', (_e, kind: unknown) => {
    if (kind === 'narrated') reportUsage('narrated_video_generate')
    else if (kind === 'film') reportUsage('short_film_generate')
  })
  const running = new Map<number, AbortController>()
  // only the window can decode audio: it is asked how loud each new clip is
  const measuring = new Map<number, (heard: SpeechMeasure | null) => void>()
  let measured = 0
  ipcMain.on('slides:narration-level-result', (_e, id: number, heard: SpeechMeasure | null) =>
    measuring.get(id)?.(typeof heard?.tailMs === 'number' ? heard : null),
  )

  ipcMain.handle('slides:narration-get', (e, slideIndex: number): NarrationView | null => {
    const session = sessions.get(e.sender.id)
    return session ? viewOf(session, slideIndex) : null
  })

  ipcMain.handle('slides:narration-overview', (e): NarrationOverview[] => {
    const session = sessions.get(e.sender.id)
    if (!session) return []
    return session.opened.deck.slides.map((_, i) => {
      const script = slideNarrationScript(session.opened, i)
      const ms = audioMs(session, i)
      const stale = script
        ? script.sentences.filter((s) => ms == null || sentenceStale(s)).length
        : 0
      return {
        sentences: script?.sentences.length ?? 0,
        stale: script && !stale && !scriptVoiced(script) ? 1 : stale,
        audioMs: ms,
      }
    })
  })

  ipcMain.handle('slides:narration-set', (e, edits: NarrationEdit[]) => {
    const session = sessions.get(e.sender.id)
    if (!session) return null
    const ops = edits.flatMap((edit): Op[] => {
      if (!session.opened.deck.slides[edit.slideIndex]) return []
      const script = scriptOf(session, edit)
      if (script) return [narrationScriptOp(session.opened, edit.slideIndex, script)]
      return slideNarrationScript(session.opened, edit.slideIndex)
        ? [{ op: 'setNarrationScript', target: { slide: edit.slideIndex }, sentences: null }]
        : []
    })
    if (!ops.length) return null
    return sessionTxn(session, { ops }) ? deck(session) : null
  })

  ipcMain.handle('slides:narration-available', () => hasGskAuth())

  ipcMain.handle('slides:narration-audio', (e, slideIndex: number): string | null => {
    const session = sessions.get(e.sender.id)
    const audio = session && narrationAudio(session.opened, slideIndex)
    if (!audio) return null
    const mime = audio.ext === 'mp3' ? 'audio/mpeg' : `audio/${audio.ext}`
    return `data:${mime};base64,${Buffer.from(audio.bytes).toString('base64')}`
  })

  let voices: NarrationVoice[] | null = null
  ipcMain.handle('slides:narration-voices', async (): Promise<NarrationVoice[]> => {
    if (voices) return voices
    if (!hasGskAuth()) return []
    try {
      const list = await gskSpeechVoices()
      if (list.length)
        voices = list.map(({ id, name, gender, language }) => ({ id, name, gender, language }))
      return voices ?? []
    } catch {
      return []
    }
  })

  const ownVoiceFile = (): string => join(app.getPath('userData'), OWN_VOICE_FILE)
  const ownVoice = (): NarrationOwnVoice => {
    const status = ownVoiceStatus(readOwnVoice(ownVoiceFile(), gskApiKey()))
    return status === 'ready' || hasSettingsInvoker() ? status : 'unavailable'
  }
  ipcMain.handle('slides:narration-own-voice', ownVoice)
  ipcMain.handle('slides:narration-own-voice-settings', () => openSettings('voice'))
  onOwnVoiceChange(() => {
    for (const id of sessions.keys())
      webContents.fromId(id)?.send('slides:narration-own-voice-changed', ownVoice())
  })

  // a voice with no clip in the app is spoken once and kept; a failure is asked for again
  const samples = new Map<string, Promise<string | null>>()
  // the user's own voice is kept by the voice it is now: another recording or account is another
  const sampleKey = (voice: string): string =>
    voice === NARRATION_OWN_VOICE
      ? `${voice}:${readOwnVoice(ownVoiceFile(), gskApiKey())?.voiceId ?? ''}`
      : voice
  const speakSample = async (voice: string): Promise<string | null> => {
    const signal = AbortSignal.timeout(OWN_VOICE_TIMEOUT_MS)
    if (voice === NARRATION_OWN_VOICE) {
      const { text } = voiceSampleText(undefined, app.getLocale())
      return mp3DataUrl(await speakInOwnVoice(ownVoiceFile(), text, { signal }))
    }
    if (!hasGskAuth()) return null
    const { text, language } = voiceSampleText(voices?.find((v) => v.id === voice)?.language)
    const dir = await mkdtemp(join(tmpdir(), 'genoffice-voice-sample-'))
    try {
      const { path } = await gskSpeech(
        { text, language, voice: voice || undefined, outputPath: join(dir, 'sample.mp3') },
        signal,
      )
      return mp3DataUrl(await readFile(path))
    } finally {
      await rm(dir, { recursive: true, force: true }).catch(() => {})
    }
  }
  ipcMain.handle('slides:narration-voice-sample', (_e, voice: unknown): Promise<string | null> => {
    if (typeof voice !== 'string') return Promise.resolve(null)
    const key = sampleKey(voice)
    const kept = samples.get(key)
    if (kept) return kept
    const made = speakSample(voice).catch(() => null)
    samples.set(key, made)
    void made.then((url) => {
      if (!url && samples.get(key) === made) samples.delete(key)
    })
    return made
  })

  ipcMain.handle('slides:narration-voice-cancel', (e) => running.get(e.sender.id)?.abort())

  ipcMain.handle(
    'slides:narration-voice',
    async (e, op: NarrationVoiceOp): Promise<NarrationVoiceResult> => {
      const session = sessions.get(e.sender.id)
      if (!session) return { slides: null, voiced: 0, error: 'no document' }
      if (!hasGskAuth()) return { slides: null, voiced: 0, error: 'signin' }
      if (running.has(e.sender.id)) return { slides: null, voiced: 0, error: 'busy' }
      const abort = new AbortController()
      running.set(e.sender.id, abort)
      let dir: string | undefined
      let n = 0
      const synth: SpeechSynth = async (text, settings, signal) => {
        if (settings.voice === NARRATION_OWN_VOICE)
          return speakInOwnVoice(ownVoiceFile(), text, {
            speed: settings.speed,
            signal: AbortSignal.any([abort.signal, AbortSignal.timeout(OWN_VOICE_TIMEOUT_MS)]),
          })
        const { path } = await gskSpeech(
          { text, outputPath: join(dir!, `s${n++}.mp3`), ...settings },
          signal,
        )
        return new Uint8Array(await readFile(path))
      }
      const level: SpeechLevel = (mp3) =>
        new Promise((resolve) => {
          if (e.sender.isDestroyed()) return resolve(null)
          const id = ++measured
          const done = (heard: SpeechMeasure | null): void => {
            clearTimeout(timer)
            measuring.delete(id)
            resolve(heard)
          }
          const timer = setTimeout(() => done(null), LEVEL_TIMEOUT_MS)
          measuring.set(id, done)
          e.sender.send('slides:narration-level', id, mp3)
        })
      const todo = op.slideIndexes.filter((i) => {
        const script = slideNarrationScript(session.opened, i)
        if (!script) return false
        return (
          op.all ||
          op.only != null ||
          audioMs(session, i) == null ||
          !scriptVoiced(script) ||
          (op.voice != null && op.voice !== (script.voice ?? '')) ||
          (op.speed != null &&
            voiceSpeed(op.voice ?? script.voice, op.speed) !== (script.speed ?? 1))
        )
      })
      const ops: Op[] = []
      let voiced = 0
      let error: string | undefined
      try {
        dir = await mkdtemp(join(tmpdir(), 'genoffice-narrate-'))
        for (const [k, i] of todo.entries()) {
          const script = slideNarrationScript(session.opened, i)!
          const before = JSON.stringify(script)
          const current = narrationAudio(session.opened, i)
          const send = (done: number, total: number): void => {
            const progress: NarrationProgress = {
              slideIndex: i,
              done,
              total,
              slide: k + 1,
              slides: todo.length,
            }
            if (!e.sender.isDestroyed()) e.sender.send('slides:narration-progress', progress)
          }
          const r = await voiceNarrationScript(
            script,
            {
              voice: (op.voice ?? script.voice ?? op.fallbackVoice) || undefined,
              language: op.language ?? script.language,
              speed: op.speed ?? script.speed,
            },
            synth,
            {
              current: current?.ext === 'mp3' ? current.bytes : null,
              all: op.all,
              ...(op.only ? { only: new Set(op.only) } : {}),
              signal: abort.signal,
              onProgress: send,
              level,
            },
          )
          // edited while it was being voiced: the audio would not say what the script says now
          if (JSON.stringify(slideNarrationScript(session.opened, i)) !== before) continue
          voiced += r.synthesized
          ops.push(
            narrationScriptOp(session.opened, i, r.script, {
              bytes: Buffer.from(r.audio.bytes).toString('base64'),
              ext: r.audio.ext,
              durationMs: r.audio.durationMs,
            }),
          )
        }
      } catch (err) {
        error = abort.signal.aborted
          ? 'cancelled'
          : err instanceof OwnVoiceLostError
            ? 'ownvoice'
            : (err as Error).message
      } finally {
        running.delete(e.sender.id)
        if (dir) await rm(dir, { recursive: true, force: true }).catch(() => undefined)
      }
      // what was voiced before a failure is kept: the next run goes on from there
      const applied =
        ops.length && sessions.get(e.sender.id) === session && sessionTxn(session, { ops })
      return {
        slides: applied ? deck(session) : null,
        voiced: applied ? voiced : 0,
        ...(error ? { error } : {}),
      }
    },
  )
}
