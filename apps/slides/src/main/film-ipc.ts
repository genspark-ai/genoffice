/**
 * What a short film needs from outside the window: its lines spoken, and the pictures the
 * deck lacks made. The window lays the speech on the film's clock and draws with the pictures.
 */
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { app, type IpcMain } from 'electron'
import {
  canGenerateImage,
  generateImageTool,
  gskSpeech,
  hasGskAuth,
  loadMediaReference,
  OWN_VOICE_FILE,
  speakInOwnVoice,
} from '@genoffice/ai-search'
import { readGeneratedImage } from '@genoffice/electron-utils'
import { NARRATION_OWN_VOICE, voiceSpeed } from '@genoffice/pptx-engine'
import type {
  FilmPictureOp,
  FilmPictureResult,
  FilmSpeechOp,
  FilmSpeechResult,
} from '../shared/ipc'
import { tm } from './i18n-main'

const LINE_TIMEOUT_MS = 90_000
const LINES_AT_ONCE = 3
const MAX_LINES = 60
const MAX_LINE_CHARS = 400
// a picture fills a 1080 × 1920 frame and is pushed into
const PICTURE_SIZE = '2k'
const DATA_URL = /^data:image\/(png|jpe?g|webp|gif);base64,(.+)$/s

export function registerFilmIpc(ipcMain: IpcMain, aiSettingsPath: () => string): void {
  const running = new Map<number, Set<AbortController>>()
  const started = (sender: number): AbortController => {
    const abort = new AbortController()
    const set = running.get(sender) ?? new Set()
    running.set(sender, set.add(abort))
    return abort
  }
  const ended = (sender: number, abort: AbortController): void => {
    running.get(sender)?.delete(abort)
  }

  ipcMain.handle('slides:film-cancel', (e) => {
    for (const abort of running.get(e.sender.id) ?? []) abort.abort()
  })

  ipcMain.handle('slides:film-can-picture', () => canGenerateImage(aiSettingsPath()))

  ipcMain.handle('slides:film-speech', async (e, op: FilmSpeechOp): Promise<FilmSpeechResult> => {
    const lines = (Array.isArray(op?.lines) ? op.lines : [])
      .slice(0, MAX_LINES)
      .map((l) => String(l).slice(0, MAX_LINE_CHARS))
    const none: FilmSpeechResult = { clips: lines.map(() => null) }
    const voice = typeof op.voice === 'string' ? op.voice : ''
    if (voice !== NARRATION_OWN_VOICE && !hasGskAuth()) return none
    const speed = voiceSpeed(voice, Number(op.speed) || 1)
    const abort = started(e.sender.id)
    const dir = await mkdtemp(join(tmpdir(), 'genoffice-film-voice-'))
    const clips: (Uint8Array | null)[] = lines.map(() => null)
    let next = 0
    const speak = async (): Promise<void> => {
      while (next < lines.length && !abort.signal.aborted) {
        const i = next++
        const signal = AbortSignal.any([abort.signal, AbortSignal.timeout(LINE_TIMEOUT_MS)])
        try {
          if (voice === NARRATION_OWN_VOICE) {
            clips[i] = await speakInOwnVoice(
              join(app.getPath('userData'), OWN_VOICE_FILE),
              lines[i]!,
              {
                speed,
                signal,
              },
            )
            continue
          }
          const { path } = await gskSpeech(
            {
              text: lines[i]!,
              outputPath: join(dir, `l${i}.mp3`),
              ...(voice ? { voice } : {}),
              ...(typeof op.language === 'string' && op.language ? { language: op.language } : {}),
              speed,
            },
            signal,
          )
          clips[i] = new Uint8Array(await readFile(path))
        } catch {
          // a line that cannot be spoken is one the film times by its length
        }
      }
    }
    try {
      await Promise.all(Array.from({ length: LINES_AT_ONCE }, speak))
      return { clips }
    } finally {
      ended(e.sender.id, abort)
      await rm(dir, { recursive: true, force: true }).catch(() => undefined)
    }
  })

  ipcMain.handle(
    'slides:film-picture',
    async (e, op: FilmPictureOp): Promise<FilmPictureResult> => {
      const abort = started(e.sender.id)
      let dir: string | undefined
      try {
        let reference = typeof op.reference === 'string' ? op.reference : ''
        const embedded = DATA_URL.exec(reference)
        if (embedded) {
          // a deck picture is handed over as a file: a data URL is too long for a command line
          dir = await mkdtemp(join(tmpdir(), 'genoffice-film-picture-'))
          reference = join(dir, `like.${embedded[1] === 'jpeg' ? 'jpg' : embedded[1]}`)
          await writeFile(reference, Buffer.from(embedded[2]!, 'base64'))
        }
        const made = await generateImageTool(
          aiSettingsPath(),
          {
            prompt: String(op.prompt ?? ''),
            ...(reference ? { referenceImageUrls: [reference] } : {}),
            ...(op.aspectRatio ? { aspectRatio: String(op.aspectRatio) } : {}),
            imageSize: PICTURE_SIZE,
            transparentBackground: op.cutout === true,
          },
          { notLoggedInError: tm('errGskCli'), ...(dir ? { mediaRoots: [dir] } : {}) },
        )
        if (abort.signal.aborted) return { error: 'cancelled' }
        if (!made.url) return { error: made.error ?? 'no picture' }
        const { bytes, mime } = readGeneratedImage(made.url) ?? (await loadMediaReference(made.url))
        return {
          bytes: new Uint8Array(bytes),
          mime,
          ...(/^https?:/i.test(made.url) ? { url: made.url } : {}),
        }
      } catch (err) {
        return { error: err instanceof Error ? err.message : String(err) }
      } finally {
        ended(e.sender.id, abort)
        if (dir) await rm(dir, { recursive: true, force: true }).catch(() => undefined)
      }
    },
  )
}
