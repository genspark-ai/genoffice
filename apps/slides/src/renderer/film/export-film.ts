/** A film to an MP4: every frame from the script's worker, the mastered soundtrack beside it. */
import { EncoderUnsupportedError, Mp4Writer } from '../video-export/encoder'
import type { VideoExportResult } from '../video-export/export-video'
import type { Film } from './generate'
import { FILM_SIZE } from '@genoffice/pipelines/slides/film-prompts'
import { FilmRunner } from './runner'
import { filmSound } from './voice'

export const FILM_FPS = 30

export async function exportFilm(
  film: Film,
  pictures: Record<string, ImageBitmap>,
  /** `short` is the frame's shorter side: 1080 or 720 */
  opts: { path: string; short: 1080 | 720 },
  onProgress: (fraction: number) => void,
  signal: AbortSignal,
): Promise<VideoExportResult> {
  let runner: FilmRunner | undefined
  let writer: Mp4Writer | undefined
  try {
    const size = FILM_SIZE[film.shape]
    const scale = opts.short / Math.min(size.width, size.height)
    runner = await FilmRunner.open({ script: film.script, plan: film.plan, size }, pictures, scale)
    const sound = await filmSound(runner, film.voice)
    const mp4 = await Mp4Writer.create({
      path: opts.path,
      width: Math.round(size.width * scale),
      height: Math.round(size.height * scale),
      fps: FILM_FPS,
      audio: sound ? 'stereo' : false,
    })
    writer = mp4
    const total = Math.max(1, Math.round(runner.seconds * FILM_FPS))
    for (let f = 0; f < total; f++) {
      if (signal.aborted) {
        await mp4.abort()
        return { ok: false, cancelled: true }
      }
      const frame = await runner.frame(f / FILM_FPS)
      try {
        await mp4.addFrame(frame)
      } finally {
        frame.close()
      }
      if (f % 5 === 0) {
        onProgress(f / total)
        await new Promise((r) => setTimeout(r, 0))
      }
    }
    if (mp4.hasAudio && sound) await mp4.addAudio(sound.left, sound.right)
    await mp4.finish()
    onProgress(1)
    return { ok: true, path: opts.path }
  } catch (e) {
    await writer?.abort()
    if (e instanceof EncoderUnsupportedError)
      return { ok: false, unsupported: true, error: e.message }
    return { ok: false, error: e instanceof Error ? e.message : String(e) }
  } finally {
    runner?.close()
  }
}
