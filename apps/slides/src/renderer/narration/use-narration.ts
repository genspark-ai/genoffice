/**
 * The narration of the open deck as the Narrate tab, the script pane and the Generate dialog
 * share it: the choices, the current slide's script, and writing, voicing and rewording it.
 */
import { useCallback, useEffect, useRef, useState } from 'react'
import type { AiSettings } from '@genoffice/ai-provider'
import type { RenderSlide } from '@genoffice/pptx-render'
import { NARRATION_OWN_VOICE, voiceSpeed } from '@genoffice/pptx-engine/narration-text'
import type {
  NarrationEdit,
  NarrationOverview,
  NarrationOwnVoice,
  NarrationView,
  NarrationVoice,
} from '../../shared/ipc'
import { showToast } from '../components/toast-bus'
import { t } from '../i18n/locale'
import {
  generateNarration,
  rewriteNarration,
  type GenerateOptions,
  type RewriteKind,
} from './generate'
import { measureSpeech } from './level'
import { loadNarrationPrefs, saveNarrationPrefs, type NarrationPrefs } from './prefs'

export type NarrationSentenceEdit = NonNullable<NarrationEdit['sentences']>[number]

export type NarrationBusy =
  | { kind: 'write'; done: number; total: number }
  | { kind: 'voice'; slide: number; slides: number; done: number; total: number }
  | { kind: 'rewrite' }

export interface NarrationState {
  prefs: NarrationPrefs
  setPrefs: (patch: Partial<NarrationPrefs>) => void
  voices: NarrationVoice[]
  ownVoice: NarrationOwnVoice
  /** Picking the user's own voice while there is none opens Settings, where it is recorded */
  pickVoice: (voice: string) => void
  /** The current slide's script; null without one */
  view: NarrationView | null
  overview: NarrationOverview[]
  busy: NarrationBusy | null
  save: (slideIndex: number, sentences: NarrationSentenceEdit[]) => Promise<boolean>
  /** Voices what the narration does not say yet; `only` voices those sentences of one slide again */
  voice: (slideIndexes: number[], only?: number[]) => Promise<boolean>
  generate: (opts: GenerateOptions, andVoice: boolean) => Promise<boolean>
  rewrite: (kind: RewriteKind) => Promise<void>
  cancel: () => void
}

export function useNarration(host: {
  slides: RenderSlide[]
  current: number
  /** The pane, the tab or the dialog is showing: the script is kept read */
  active: boolean
  applyDeck: (slides: RenderSlide[]) => void
  aiSettings: AiSettings | null
  /** Typed text not stored yet (the notes box) goes to the document first */
  flush: () => Promise<void> | void
}): NarrationState {
  const hostRef = useRef(host)
  hostRef.current = host
  const [prefs, setPrefsState] = useState(loadNarrationPrefs)
  const prefsRef = useRef(prefs)
  prefsRef.current = prefs
  const [voices, setVoices] = useState<NarrationVoice[]>([])
  const [view, setView] = useState<NarrationView | null>(null)
  const [overview, setOverview] = useState<NarrationOverview[]>([])
  const [busy, setBusy] = useState<NarrationBusy | null>(null)
  const busyRef = useRef(false)
  const abortRef = useRef<AbortController | null>(null)

  const setPrefs = useCallback((patch: Partial<NarrationPrefs>) => {
    setPrefsState((cur) => {
      const next = { ...cur, ...patch }
      next.speed = voiceSpeed(next.voice, next.speed)
      saveNarrationPrefs(next)
      return next
    })
  }, [])

  const { slides, current, active } = host
  useEffect(() => {
    if (!active) return
    let stale = false
    void Promise.all([
      window.slidesApi.getNarration(current),
      window.slidesApi.getNarrationOverview(),
    ]).then(([v, o]) => {
      if (stale) return
      setView(v)
      setOverview(o)
    })
    return () => {
      stale = true
    }
  }, [active, current, slides])

  const [ownVoice, setOwnVoice] = useState<NarrationOwnVoice>('unavailable')
  // signing in or out changes whose voice it is and tells nobody: asked again on the way back
  useEffect(() => {
    if (!active) return
    const read = (): void => void window.slidesApi.narrationOwnVoice().then(setOwnVoice)
    read()
    window.addEventListener('focus', read)
    const off = window.slidesApi.onNarrationOwnVoice(setOwnVoice)
    return () => {
      window.removeEventListener('focus', read)
      off()
    }
  }, [active])
  const pickVoice = useCallback(
    (voice: string) => {
      if (voice !== NARRATION_OWN_VOICE) return setPrefs({ voice })
      void window.slidesApi.narrationOwnVoice().then((state) => {
        setOwnVoice(state)
        if (state === 'ready') setPrefs({ voice })
        else void window.slidesApi.openOwnVoiceSettings()
      })
    },
    [setPrefs],
  )

  const wantVoices = active && voices.length === 0
  useEffect(() => {
    if (!wantVoices) return
    let gone = false
    void window.slidesApi.narrationVoices().then((list) => {
      if (!gone && list.length) setVoices(list)
    })
    return () => {
      gone = true
    }
  }, [wantVoices])

  useEffect(
    () =>
      window.slidesApi.onNarrationProgress((p) => {
        if (busyRef.current)
          setBusy({ kind: 'voice', slide: p.slide, slides: p.slides, done: p.done, total: p.total })
      }),
    [],
  )

  useEffect(() => window.slidesApi.onNarrationLevel(measureSpeech), [])

  // one write at a time, and nothing reads the script while one is on its way
  const writes = useRef<Promise<unknown>>(Promise.resolve())
  const write = useCallback((edits: NarrationEdit[]): Promise<boolean> => {
    if (!edits.length) return Promise.resolve(false)
    const run = writes.current.then(async () => {
      await hostRef.current.flush()
      const deck = await window.slidesApi.setNarration(edits)
      if (deck) hostRef.current.applyDeck(deck)
      return !!deck
    })
    writes.current = run.catch(() => undefined)
    return run
  }, [])

  // a run has the script: an edit from the pane would be read half-way or overwrite its result
  const lockedRef = useRef(false)
  const save = useCallback(
    (slideIndex: number, sentences: NarrationSentenceEdit[]) =>
      lockedRef.current
        ? Promise.resolve(false)
        : write([{ slideIndex, sentences: sentences.length ? sentences : null }]),
    [write],
  )

  const runVoice = useCallback(async (slideIndexes: number[], only?: number[]) => {
    const p = prefsRef.current
    setBusy({ kind: 'voice', slide: 1, slides: slideIndexes.length, done: 0, total: 0 })
    const r = await window.slidesApi.voiceNarration({
      slideIndexes,
      ...(only
        ? { only, ...(p.voice ? { fallbackVoice: p.voice } : {}) }
        : { voice: p.voice ?? '', speed: p.speed }),
    })
    if (r.slides) hostRef.current.applyDeck(r.slides)
    if (r.error === 'signin') showToast(t('narrSignIn'), 'error')
    else if (r.error === 'ownvoice') showToast(t('narrVoiceOwnMissing'), 'error')
    else if (r.error && r.error !== 'cancelled' && r.error !== 'busy')
      showToast(t('narrVoiceFailed', { error: r.error }), 'error')
    else if (!r.error) showToast(r.voiced ? t('narrVoiceDone', { n: r.voiced }) : t('narrNothing'))
    return !r.error
  }, [])

  const guarded = useCallback(async (run: () => Promise<boolean>): Promise<boolean> => {
    if (busyRef.current) return false
    busyRef.current = true
    try {
      // saves started while this waits are waited for too
      for (let seen; seen !== writes.current;) await (seen = writes.current)
      lockedRef.current = true
      return await run()
    } finally {
      lockedRef.current = false
      busyRef.current = false
      abortRef.current = null
      setBusy(null)
    }
  }, [])

  const voice = useCallback(
    (slideIndexes: number[], only?: number[]) =>
      guarded(async () => {
        await hostRef.current.flush()
        return runVoice(slideIndexes, only)
      }),
    [guarded, runVoice],
  )

  const generate = useCallback(
    (opts: GenerateOptions, andVoice: boolean) =>
      guarded(async () => {
        const { slides: deck, aiSettings } = hostRef.current
        if (!aiSettings) return false
        const abort = new AbortController()
        abortRef.current = abort
        setBusy({ kind: 'write', done: 0, total: 0 })
        let edits: NarrationEdit[]
        let failed: string | undefined
        try {
          await hostRef.current.flush()
          ;({ edits, failed } = await generateNarration(
            deck,
            aiSettings,
            opts,
            (done, total) => setBusy({ kind: 'write', done, total }),
            abort.signal,
          ))
        } catch (err) {
          if (!abort.signal.aborted)
            showToast(t('narrFailed', { error: (err as Error).message }), 'error')
          return false
        }
        if (!edits.length || !(await write(edits))) {
          showToast(t('narrFailed', { error: failed ?? t('narrEmpty') }), 'error')
          return false
        }
        // the notes read as written are kept; the slides the model was to write are missing
        if (failed) {
          showToast(t('narrFailed', { error: failed }), 'error')
          return false
        }
        if (!andVoice) {
          showToast(t('narrDone', { n: edits.length }))
          return true
        }
        return runVoice(edits.map((e) => e.slideIndex))
      }),
    [guarded, runVoice, write],
  )

  const rewrite = useCallback(
    async (kind: RewriteKind) => {
      await guarded(async () => {
        const { slides: deck, current: index, aiSettings } = hostRef.current
        const slide = deck[index]
        const now = await window.slidesApi.getNarration(index)
        if (!slide || !aiSettings || !now?.sentences.length) return false
        const abort = new AbortController()
        abortRef.current = abort
        setBusy({ kind: 'rewrite' })
        try {
          const sentences = await rewriteNarration(
            aiSettings,
            slide,
            index,
            now.sentences.map(({ text, say, sourceId, paragraph, action, also }) => ({
              text,
              ...(say ? { say } : {}),
              ...(sourceId ? { sourceId, paragraph, action, ...(also ? { also } : {}) } : {}),
            })),
            kind,
            abort.signal,
          )
          return await write([{ slideIndex: index, sentences }])
        } catch (err) {
          if (!abort.signal.aborted)
            showToast(t('narrFailed', { error: (err as Error).message }), 'error')
          return false
        }
      })
    },
    [guarded, write],
  )

  const cancel = useCallback(() => {
    abortRef.current?.abort()
    void window.slidesApi.cancelNarrationVoice()
  }, [])

  return {
    prefs,
    setPrefs,
    voices,
    ownVoice,
    pickVoice,
    view,
    overview,
    busy,
    save,
    voice,
    generate,
    rewrite,
    cancel,
  }
}
