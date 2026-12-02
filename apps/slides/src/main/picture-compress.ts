/** Compress Pictures: what to cut away and how far to scale one picture down. */
import type { GroupElement, PictureElement, SlideElement } from '@genoffice/pptx-engine'

export interface CompressPlan {
  /** source pixels kept, when cropped areas are deleted */
  crop?: { x: number; y: number; width: number; height: number }
  /** the pixel size the kept area is scaled to */
  size: { width: number; height: number }
}

type SrcRect = { l: number; t: number; r: number; b: number }

/**
 * `ppi` null keeps the resolution. A crop that reaches outside the image (a
 * negative side) is left as it is: there is nothing to delete past the edge.
 * null when the picture would come out the same.
 */
export function compressPlan(
  natural: { width: number; height: number },
  frameEmu: { cx: number; cy: number },
  srcRect: SrcRect | undefined,
  ppi: number | null,
  deleteCropped: boolean,
): CompressPlan | null {
  const { width, height } = natural
  if (width <= 0 || height <= 0) return null
  const sr = srcRect ?? { l: 0, t: 0, r: 0, b: 0 }
  const cropped = sr.l > 0 || sr.t > 0 || sr.r > 0 || sr.b > 0
  const inside = sr.l >= 0 && sr.t >= 0 && sr.r >= 0 && sr.b >= 0
  const cut = deleteCropped && cropped && inside
  const x = cut ? Math.min(width - 1, Math.round(sr.l * width)) : 0
  const y = cut ? Math.min(height - 1, Math.round(sr.t * height)) : 0
  // rounded on its own, the far edge could land a pixel past the image
  const keptW = cut
    ? Math.max(1, Math.min(width - x, Math.round(width * (1 - sr.l - sr.r))))
    : width
  const keptH = cut
    ? Math.max(1, Math.min(height - y, Math.round(height * (1 - sr.t - sr.b))))
    : height
  // the frame shows the visible part of the image, whether or not the rest is kept
  const shownW = Math.max(1, width * (1 - sr.l - sr.r))
  const shownH = Math.max(1, height * (1 - sr.t - sr.b))
  // a picture stretched one way keeps the resolution on the side that needs more
  const scale = ppi
    ? Math.min(
        1,
        Math.max(((frameEmu.cx / 914400) * ppi) / shownW, ((frameEmu.cy / 914400) * ppi) / shownH),
      )
    : 1
  // a few percent smaller is not worth the resampling loss
  const shrink = scale < 0.95
  if (!cut && !shrink) return null
  const k = shrink ? scale : 1
  return {
    ...(cut ? { crop: { x, y, width: keptW, height: keptH } } : {}),
    size: { width: Math.max(1, Math.round(keptW * k)), height: Math.max(1, Math.round(keptH * k)) },
  }
}

export interface CompressTarget {
  el: PictureElement
  /** the top-level group the picture is a member of, at any depth */
  groupId?: string
  /** the size the picture is shown at on the slide (EMU), group scaling applied */
  frame: { cx: number; cy: number }
}

/**
 * The pictures Compress Pictures reaches, members of groups included. `only` limits it
 * to those elements; a group named there brings every picture inside it.
 */
export function compressTargets(elements: SlideElement[], only?: string[]): CompressTarget[] {
  const out: CompressTarget[] = []
  const walk = (
    els: SlideElement[],
    groupId: string | undefined,
    sx: number,
    sy: number,
    picked: boolean,
  ): void => {
    for (const el of els) {
      const mine = picked || !only || only.includes(el.id)
      if (el.type === 'group') {
        const grp = el as GroupElement
        const ext = grp.transform.offset
        const ch = grp.childOffset
        walk(
          grp.children,
          groupId ?? grp.id,
          sx * (ch && ch.cx > 0 ? ext.cx / ch.cx : 1),
          sy * (ch && ch.cy > 0 ? ext.cy / ch.cy : 1),
          mine,
        )
      } else if (el.type === 'picture' && mine && !el.media && !el.model3d && !el.layerRef) {
        const { cx, cy } = el.transform.offset
        out.push({ el, ...(groupId ? { groupId } : {}), frame: { cx: cx * sx, cy: cy * sy } })
      }
    }
  }
  walk(elements, undefined, 1, 1, false)
  return out
}
