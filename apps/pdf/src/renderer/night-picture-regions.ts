import { AnnotationMode } from 'pdfjs-dist/legacy/build/pdf.mjs'
import { BACKGROUND_TURN, drawAndCount, releaseDrawnPage, renderTurn } from './render-turns'
import type { PDFPageProxy } from 'pdfjs-dist'

type Point = readonly [number, number]
/** Corners of a painted picture in drawing order, as fractions of the page */
export type PictureQuad = readonly [Point, Point, Point, Point]
/** left, top, right, bottom as fractions of the page */
export type PageRect = readonly [number, number, number, number]

/** pdf.js reports six numbers per picture it painted (`recordImages`): an origin and the ends of its two edges */
export function pictureQuads(coordinates: ArrayLike<number> | null | undefined): PictureQuad[] {
  const quads: PictureQuad[] = []
  for (let i = 0; coordinates && i + 5 < coordinates.length; i += 6) {
    const o: Point = [coordinates[i]!, coordinates[i + 1]!]
    const a: Point = [coordinates[i + 2]!, coordinates[i + 3]!]
    const b: Point = [coordinates[i + 4]!, coordinates[i + 5]!]
    quads.push([o, a, [a[0] + b[0] - o[0], a[1] + b[1] - o[1]], b])
  }
  return quads
}

/**
 * At night a live-preview patch is inverted like the page under it, but the
 * page shows its pictures uninverted. This is a CSS mask that keeps only the
 * pictures of the patch, for an uninverted copy laid over it. `view` is the
 * part of the page the patch shows; a picture centered in a `hidden` rect was
 * moved or removed by a pending edit, so the patch shows what is behind it.
 * Returns null when the patch shows no picture.
 */
export function pictureRegionMask(
  quads: readonly PictureQuad[],
  view: PageRect,
  hidden: readonly PageRect[],
): string | null {
  const viewWidth = view[2] - view[0]
  const viewHeight = view[3] - view[1]
  if (viewWidth <= 0 || viewHeight <= 0) return null
  const paths: string[] = []
  for (const quad of quads) {
    const cx = (quad[0][0] + quad[2][0]) / 2
    const cy = (quad[0][1] + quad[2][1]) / 2
    if (hidden.some((r) => cx >= r[0] && cx <= r[2] && cy >= r[1] && cy <= r[3])) continue
    const points = quad.map(([x, y]) => [(x - view[0]) / viewWidth, (y - view[1]) / viewHeight])
    if (points.every(([x]) => x! < 0) || points.every(([x]) => x! > 1)) continue
    if (points.every(([, y]) => y! < 0) || points.every(([, y]) => y! > 1)) continue
    // one path per picture: a mirrored picture winds the other way and would cancel an overlap
    paths.push(
      `<path d='M${points.map(([x, y]) => `${x!.toFixed(4)} ${y!.toFixed(4)}`).join('L')}Z'/>`,
    )
  }
  if (paths.length === 0) return null
  const svg =
    "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 1 1' preserveAspectRatio='none'>" +
    `${paths.join('')}</svg>`
  return `url("data:image/svg+xml,${encodeURIComponent(svg)}")`
}

const RECORD_SIZE = 256
const recorded = new WeakMap<PDFPageProxy, Map<number, Promise<PictureQuad[]>>>()
const recording = new WeakMap<PDFPageProxy, Promise<unknown>>()

/** Where the page paints its pictures at `rotation`, from a small offscreen render */
export function recordPictureQuads(page: PDFPageProxy, rotation: number): Promise<PictureQuad[]> {
  let byRotation = recorded.get(page)
  if (!byRotation) {
    byRotation = new Map()
    recorded.set(page, byRotation)
  }
  const known = byRotation.get(rotation)
  if (known) return known
  const record = async (): Promise<PictureQuad[]> => {
    const full = page.getViewport({ scale: 1, rotation })
    const viewport = page.getViewport({
      scale: RECORD_SIZE / Math.max(full.width, full.height),
      rotation,
    })
    const canvas = document.createElement('canvas')
    canvas.width = Math.max(1, Math.ceil(viewport.width))
    canvas.height = Math.max(1, Math.ceil(viewport.height))
    // pdf.js records once per page and keeps the result, whatever the rotation was
    const slot = page as { imageCoordinates?: ArrayLike<number> | null }
    const turn = renderTurn(BACKGROUND_TURN)
    await turn.ready
    slot.imageCoordinates = null
    let operators = 0
    try {
      const drawn = await drawAndCount(page, {
        canvas,
        viewport,
        recordImages: true,
        annotationMode: AnnotationMode.ENABLE_FORMS,
      })
      operators = drawn.operators
      if (drawn.failure) throw drawn.failure.error
      return pictureQuads(slot.imageCoordinates)
    } finally {
      canvas.width = 0
      canvas.height = 0
      await releaseDrawnPage(page, operators).finally(turn.done)
    }
  }
  // renders that record are serialized per page: they share the page's one result slot
  const run = (recording.get(page) ?? Promise.resolve()).then(record, record)
  recording.set(page, run)
  byRotation.set(rotation, run)
  run.catch(() => byRotation.delete(rotation))
  return run
}
