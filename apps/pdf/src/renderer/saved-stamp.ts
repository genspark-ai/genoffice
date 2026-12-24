import type { LocalDrawing } from './DrawLayer'
import type { SavedShapeAnnot } from './shape-hit'
import type { DrawingInput, SavedStampPicture } from '../shared/ipc'

type Rect = [number, number, number, number]

/** The selected stamp of the file, shown through the drawing layer so it moves and
    resizes like a stamp that is not saved yet. It becomes an edit only once moved. */
export const SAVED_STAMP_DRAWING_ID = 'saved-stamp'

export const isSavedStamp = (a: { type: string }): boolean => a.type === 'stamp'

export const savedStampKey = (a: SavedShapeAnnot): string =>
  `${a.pageIndex}:${a.objNum}:${a.rect.map((v) => Math.round(v * 10)).join(',')}`

/** A stamp's picture and the page display rotation (degrees) it was drawn for */
export interface StampPicture {
  image: string
  rot: number
}

/** A stamp of the file as the image drawing that stands for it, at `rect` */
export function savedStampDrawing(
  annot: SavedShapeAnnot,
  picture: StampPicture,
  rect: Rect = annot.rect,
): Extract<DrawingInput, { kind: 'image' }> {
  return {
    kind: 'image',
    pageIndex: annot.pageIndex,
    image: picture.image,
    rect,
    saved: { objNum: annot.objNum, rect: annot.rect, pictureRot: picture.rot },
  }
}

/** Degrees clockwise a drawing's picture is turned to show on a page now at `rot`:
    a stamp of the file turns with its page, a picture placed in the session does not */
export function pictureTurn(d: DrawingInput, rot: number): number {
  if (d.kind !== 'image' || d.saved?.pictureRot === undefined) return 0
  return (((rot - d.saved.pictureRot) % 360) + 360) % 360
}

/** The stamp in the file a drawing stands for, or null for a drawing of its own */
export function liftedStampAnnot(d: DrawingInput): SavedShapeAnnot | null {
  if (d.kind !== 'image' || !d.saved) return null
  return {
    pageIndex: d.pageIndex,
    objNum: d.saved.objNum,
    type: 'stamp',
    rect: d.saved.rect,
    outline: { paths: [], box: d.saved.rect },
  }
}

/** same tolerance as the save-side matchers (annot-delete.ts, annot-remove.ts) */
const RECT_TOL = 2

function sameRect(a: readonly number[], b: readonly number[]): boolean {
  const box = (r: readonly number[]): number[] => [
    Math.min(r[0]!, r[2]!),
    Math.min(r[1]!, r[3]!),
    Math.max(r[0]!, r[2]!),
    Math.max(r[1]!, r[3]!),
  ]
  const [p, q] = [box(a), box(b)]
  return p.every((v, i) => Math.abs(v - q[i]!) <= RECT_TOL)
}

/**
 * The stamps among `onPage` that pending drawings stand for. A full save renumbers
 * objects, so a drawing made while it ran names its stamp the way the save does:
 * the stamp with that rect, by number when the number still is that stamp.
 */
export function liftedStamps(
  drawings: readonly LocalDrawing[],
  pageIndex: number,
  onPage: readonly SavedShapeAnnot[],
): Set<SavedShapeAnnot> {
  const out = new Set<SavedShapeAnnot>()
  for (const d of drawings) {
    const lifted = liftedStampAnnot(d.input)
    if (!lifted || lifted.pageIndex !== pageIndex) continue
    const same = onPage.filter((a) => isSavedStamp(a) && sameRect(a.rect, lifted.rect))
    const stamp = same.find((a) => a.objNum === lifted.objNum) ?? same[0]
    if (stamp) out.add(stamp)
  }
  return out
}

/** A stamp of the file as a save in flight leaves it: on `pageIndex`, from `from` to `to` */
export interface StampMove {
  pageIndex: number
  from: Rect
  to: Rect
}

export const stampMovesOf = (drawings: readonly LocalDrawing[]): StampMove[] =>
  drawings.flatMap((d) => {
    const lifted = liftedStampAnnot(d.input)
    return lifted && d.input.kind === 'image'
      ? [{ pageIndex: lifted.pageIndex, from: lifted.rect, to: d.input.rect }]
      : []
  })

/** `moves` less the ones the save reported it could not make */
export const movesWritten = (
  moves: readonly StampMove[],
  skipped: readonly { pageIndex: number; rect: Rect }[],
): StampMove[] =>
  moves.filter((m) => !skipped.some((s) => s.pageIndex === m.pageIndex && sameRect(s.rect, m.from)))

/** A saved annotation as it is once `moves` are in the file: a stamp one of them
    moved is found at its new rect, anything else where it was */
export function afterStampMoves<A extends { pageIndex: number; type: string; rect: Rect }>(
  annot: A,
  moves: readonly StampMove[],
): A {
  if (!isSavedStamp(annot)) return annot
  const move = moves.find((m) => m.pageIndex === annot.pageIndex && sameRect(m.from, annot.rect))
  if (!move) return annot
  return 'outline' in annot
    ? { ...annot, rect: move.to, outline: { paths: [], box: move.to } }
    : { ...annot, rect: move.to }
}

export const movedRect = (r: Rect, dx: number, dy: number): Rect => [
  r[0] + dx,
  r[1] + dy,
  r[2] + dx,
  r[3] + dy,
]

/** Straight RGBA pixels as a base64 PNG; null where no canvas can be had */
export function rgbaToPng(picture: SavedStampPicture): string | null {
  const canvas = document.createElement('canvas')
  canvas.width = picture.width
  canvas.height = picture.height
  const ctx = canvas.getContext('2d')
  if (!ctx) return null
  const data = new ImageData(picture.width, picture.height)
  data.data.set(picture.rgba)
  ctx.putImageData(data, 0, 0)
  return canvas.toDataURL('image/png').split(',')[1] ?? null
}
