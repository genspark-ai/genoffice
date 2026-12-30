/**
 * Layout faults of a film found from the text its frames draw: off the frame, in the caption
 * band, or over each other.
 */
import type { FilmFrameSize, FilmRunner, FilmTextBox } from './runner'

const STEP_SECONDS = 0.25
const MAX_FAULTS = 20

function overlap(a: FilmTextBox, b: FilmTextBox): boolean {
  const w = Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x)
  const h = Math.min(a.y + a.h, b.y + b.h) - Math.max(a.y, b.y)
  return w > 4 && h > Math.min(a.h, b.h) * 0.25
}

const quote = (s: string): string => `"${s.length > 24 ? `${s.slice(0, 24)}…` : s}"`

/** The band the app draws the spoken line's caption in: film-kit.js filmCaptionBand. */
export function captionBand({ width, height }: FilmFrameSize): { y: number; h: number } {
  return height > width
    ? { y: Math.round(height * 0.7), h: Math.round(height * 0.085) }
    : { y: Math.round(height * 0.84), h: Math.round(height * 0.1) }
}

export function frameFaults(boxes: FilmTextBox[], size: FilmFrameSize): string[] {
  const out: string[] = []
  const band = captionBand(size)
  for (const b of boxes) {
    const span = `(x ${Math.round(b.x)}–${Math.round(b.x + b.w)}, y ${Math.round(b.y)}–${Math.round(b.y + b.h)})`
    if (b.x < 0 || b.y < 0 || b.x + b.w > size.width || b.y + b.h > size.height)
      out.push(`${quote(b.text)} runs off the frame ${span}`)
    else if (b.y + b.h > band.y + 4 && b.y < band.y + band.h - 4)
      out.push(
        `${quote(b.text)} sits where the caption is drawn, y ${band.y}–${band.y + band.h} ${span}: keep text inside k.safe`,
      )
  }
  boxes.forEach((a, i) => {
    for (const b of boxes.slice(i + 1))
      if (a.text !== b.text && (a.layer ?? 0) === (b.layer ?? 0) && overlap(a, b))
        out.push(`${quote(a.text)} overlaps ${quote(b.text)}`)
  })
  return out
}

/** Faults over the whole film, each once, with the first moment it shows. */
export async function filmFaults(film: FilmRunner, signal?: AbortSignal): Promise<string[]> {
  const first = new Map<string, string>()
  for (let t = 0; t < film.seconds; t += STEP_SECONDS) {
    if (signal?.aborted) throw new Error('aborted')
    const boxes = await film.textAt(t)
    const scene = boxes[0]?.scene
    for (const fault of frameFaults(boxes, film.size))
      if (!first.has(fault))
        first.set(fault, `scene ${scene}, ${(t - film.sceneStart(t)).toFixed(1)}s in`)
  }
  return [...first].slice(0, MAX_FAULTS).map(([fault, at]) => `${at}: ${fault}`)
}
