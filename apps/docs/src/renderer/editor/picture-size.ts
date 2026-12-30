import type { Editor } from '@tiptap/core'
import { NodeSelection } from '@tiptap/pm/state'
import { twipsToPx } from '../units'
import { originalPictureSizeOf } from './picture-bytes'
import { runPictureShownShare } from './picture-props'

/** Word's bounds for a picture's side: 0.01" to 22" */
export const PICTURE_TWIPS_MIN = 14
export const PICTURE_TWIPS_MAX = 31680

export const clampPictureTwips = (twips: number): number =>
  Math.min(PICTURE_TWIPS_MAX, Math.max(PICTURE_TWIPS_MIN, twips))

export interface PictureSizePx {
  w: number
  h: number
}

/** The size a picture takes when one side is set; with the aspect ratio locked the other side follows. */
export function sizeWithSide(
  now: PictureSizePx,
  dim: 'w' | 'h',
  twips: number,
  lockAspect: boolean,
): PictureSizePx {
  const px = twipsToPx(clampPictureTwips(twips))
  const side = Math.max(1, Math.round(px))
  return dim === 'w'
    ? { w: side, h: lockAspect ? Math.max(1, Math.round((px * now.h) / now.w)) : now.h }
    : { w: lockAspect ? Math.max(1, Math.round((px * now.w) / now.h)) : now.w, h: side }
}

/** The size at a percentage of the picture's own size, both sides alike; null past the size bounds. */
export function sizeAtScale(original: PictureSizePx, percent: number): PictureSizePx | null {
  if (!Number.isFinite(percent) || percent <= 0) return null
  const w = (original.w * percent) / 100
  const h = (original.h * percent) / 100
  const fits = (px: number) =>
    px >= twipsToPx(PICTURE_TWIPS_MIN) && px <= twipsToPx(PICTURE_TWIPS_MAX)
  if (!fits(w) || !fits(h)) return null
  return { w: Math.max(1, Math.round(w)), h: Math.max(1, Math.round(h)) }
}

/** What the picture is scaled by, in whole percent; null when its sides are scaled differently. */
export function scaleOf(original: PictureSizePx, now: PictureSizePx): number | null {
  // sizes are whole pixels: each side may be half a pixel off the scale it was given
  const scale = (now.w + now.h) / (original.w + original.h)
  const off = (side: 'w' | 'h') => Math.abs(now[side] - original[side] * scale)
  return off('w') <= 1 && off('h') <= 1 ? Math.round(scale * 1000) / 10 : null
}

const isRunPicture = (editor: Editor): boolean => {
  const sel = editor.state.selection
  return sel instanceof NodeSelection && sel.node.type.name === 'docInlineImage'
}

/** The picture's own size as Word counts it: a picture its file crops counts the part the crop shows;
 *  with `uncropped`, the whole picture (Reset Picture & Size removes the crop too). */
export async function ownPictureSize(
  ed: Editor,
  url: string,
  uncropped = false,
): Promise<PictureSizePx> {
  const sel = ed.state.selection
  const shown =
    !uncropped && isRunPicture(ed) && sel instanceof NodeSelection
      ? runPictureShownShare(sel.node.attrs)
      : { w: 1, h: 1 }
  const whole = await originalPictureSizeOf(url)
  return { w: whole.width * shown.w, h: whole.height * shown.h }
}

/** a cell picture resets to its cell's width at most (Word clips a wider one): the
 *  text column stands in for every other host */
export function pictureHostWidthPx(ed: Editor, columnWidthPx: number): number {
  const sel = ed.state.selection
  if (!isRunPicture(ed)) return columnWidthPx
  const dom = ed.view.nodeDOM(sel.from) as HTMLElement | null
  const cell = dom?.closest<HTMLElement>('.page-hf-cell, td, th')
  if (!cell) return columnWidthPx
  const cs = getComputedStyle(cell)
  const inner = cell.clientWidth - parseFloat(cs.paddingLeft) - parseFloat(cs.paddingRight)
  return inner > 0 ? inner : columnWidthPx
}

/** Word's Reset Size: the picture's own size at the density its file states. A picture wider
 *  than the text column is fitted to it (the page cannot show the overflow). Null when the
 *  bytes cannot be read. */
export async function resetPictureSizeOf(
  ed: Editor,
  url: string,
  columnWidthPx: number,
  opts?: { uncropped?: boolean },
): Promise<PictureSizePx | null> {
  try {
    const own = await ownPictureSize(ed, url, !!opts?.uncropped)
    const scale = Math.min(1, pictureHostWidthPx(ed, columnWidthPx) / own.w)
    return {
      w: Math.max(1, Math.round(own.w * scale)),
      h: Math.max(1, Math.round(own.h * scale)),
    }
  } catch {
    return null
  }
}
