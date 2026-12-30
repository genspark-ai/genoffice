/** A deck's short film made in the app: the model of the AI panel, the narration voice, made pictures. */
import type { AiSettings } from '@genoffice/ai-provider'
import type { RenderSlide } from '@genoffice/pptx-render'
import { askModel } from '../narration/llm'
import { loadImages } from '../linked-show'
import { filmBrief } from './brief'
import {
  makeFilm,
  type Film,
  type FilmAsk,
  type FilmRevise,
  type FilmStage,
  type FilmStudio,
} from './make'
import type { FilmPicture } from './pictures'

export type { Film, FilmRevise, FilmStage } from './make'

// a deck just opened is still decoding its pictures, and writing the film takes far longer
const IMAGE_WAIT_MS = 30_000

const FRAME_RATIO = { tall: '9:16', wide: '16:9', square: '1:1' } as const

async function dataUrl(blob: Blob): Promise<string> {
  const reader = new FileReader()
  const read = new Promise<string>((resolve, reject) => {
    reader.onload = () => resolve(String(reader.result))
    reader.onerror = () => reject(reader.error ?? new Error('unreadable picture'))
  })
  reader.readAsDataURL(blob)
  return read
}

/** A made picture; without an address of its own, its bytes are what a later picture is matched to. */
async function pictureOf(bytes: Uint8Array, mime: string, address?: string): Promise<FilmPicture> {
  const blob = new Blob([new Uint8Array(bytes)], { type: mime })
  const url = URL.createObjectURL(blob)
  const ref = address ?? (await dataUrl(blob))
  const img = new Image()
  img.src = url
  await img.decode()
  return { url, img, ref }
}

/** The film studio of the app: the model of the AI panel, the narration voice, made pictures. */
export async function appStudio(settings: AiSettings, signal: AbortSignal): Promise<FilmStudio> {
  const canMakePictures = await window.slidesApi.filmCanPicture().catch(() => false)
  signal.addEventListener('abort', () => void window.slidesApi.filmCancel(), { once: true })
  return {
    ask: (system, user, room) =>
      askModel(
        settings,
        system,
        user,
        signal,
        room ? Math.max(room, settings.maxOutputTokens ?? 0) : undefined,
      ),
    speak: async (lines, language, voice) =>
      (
        await window.slidesApi.filmSpeech({
          lines,
          ...(language ? { language } : {}),
          ...(voice.voice ? { voice: voice.voice } : {}),
          speed: voice.speed,
        })
      ).clips,
    canMakePictures,
    picture: async (ask, like) => {
      const r = await window.slidesApi.filmPicture({
        prompt: ask.prompt,
        aspectRatio: FRAME_RATIO[ask.frame],
        cutout: ask.cutout,
        ...(like ? { reference: like.ref ?? like.url } : {}),
      })
      return r.bytes && r.mime ? pictureOf(r.bytes, r.mime, r.url) : null
    },
  }
}

export async function generateFilm(
  input: {
    slides: RenderSlide[]
    images: Map<string, HTMLImageElement>
    settings: AiSettings
    ask: FilmAsk
    revise?: FilmRevise
  },
  onStage: (stage: FilmStage) => void,
  signal: AbortSignal,
): Promise<Film> {
  // a film being changed keeps the deck pictures it was written with, under their ids
  const keptDeck = input.revise
    ? new Map([...input.revise.film.pictures].filter(([id]) => id.startsWith('p')))
    : undefined
  const { brief, pictures } = filmBrief(
    input.slides,
    await loadImages(input.slides, input.images, IMAGE_WAIT_MS),
    keptDeck,
  )
  return makeFilm(
    { brief, pictures, ask: input.ask, ...(input.revise ? { revise: input.revise } : {}) },
    await appStudio(input.settings, signal),
    onStage,
    signal,
  )
}
