import { drawingAnchorMeta, sideStripOf } from './parse-drawing-geometry'
import type { ImageWrap } from './types'

/**
 * The side an object at an offset hugs when text may wrap on both sides of it:
 * the object's CENTER past mid-body (~4680 twips usable half on Letter/A4) means
 * the right side. A left-edge test misclassifies wide pictures whose X sits
 * before the midline but whose body fills the right half (public issue #118).
 */
export const sideAtOffset = (xEmu: number, widthEmu: number): 'left' | 'right' =>
  xEmu + widthEmu / 2 > 4680 * 635 ? 'right' : 'left'

/**
 * The wrap a picture's wp:anchor reads as: the reader and every writer that
 * changes a wrap go by this one decision. `undefined` without an anchor (in line).
 * A picture `block` in a side-margin strip hugs the side its strip is on.
 */
export function anchorWrapOf(xml: string, block = false): ImageWrap | undefined {
  const anchor = /<wp:anchor[^>]*>/.exec(xml)?.[0]
  if (!anchor) return undefined
  // an explicit wrap element wins over behindDoc: Word draws a
  // behindDoc+wrapTight object behind the text and still wraps around it
  if (
    /behindDoc\s*=\s*["']1["']/.test(anchor) &&
    !/<wp:wrap(Square|Tight|Through|TopAndBottom)/.test(xml)
  )
    return 'behind'
  if (/<wp:wrapTopAndBottom/.test(xml)) return 'topBottom'
  const kind = /<wp:wrap(Square|Tight|Through)/.exec(xml)?.[1]
  if (!kind) return 'front'
  const alignRight =
    /<wp:positionH[^>]*>(?:(?!<\/wp:positionH>)[\s\S])*?<wp:align>right<\/wp:align>/.test(xml)
  // column-relative only: margin/page align pairs are the position-gallery
  // presets and keep their square wrap (imagePosH/V round-trip)
  const alignCenter =
    /<wp:positionH[^>]*relativeFrom\s*=\s*["']column["'][^>]*>(?:(?!<\/wp:positionH>)[\s\S])*?<wp:align>center<\/wp:align>/.test(
      xml,
    )
  // centered object wrapping both sides: no both-side wrap in the
  // renderer, so approximate with the topBottom centered slot
  if (alignCenter) return 'topBottom'
  // wrapText names the side the text goes on — the object floats opposite
  const wrapText = /<wp:wrap(?:Square|Tight|Through)[^>]*wrapText\s*=\s*["']([^"']+)["']/.exec(
    xml,
  )?.[1]
  const posH = /<wp:positionH[^>]*>([\s\S]*?)<\/wp:positionH>/.exec(xml)?.[1] ?? ''
  const offX = Number(/<wp:posOffset>(-?\d+)<\/wp:posOffset>/.exec(posH)?.[1] ?? NaN)
  const extentCx = Number(/<wp:extent[^>]*\bcx\s*=\s*["'](\d+)["']/.exec(xml)?.[1] ?? NaN)
  const side =
    (block ? sideStripOf(drawingAnchorMeta(xml)) : undefined) ??
    (alignRight || wrapText === 'left'
      ? 'right'
      : wrapText === 'right'
        ? 'left'
        : sideAtOffset(offX, Number.isFinite(extentCx) ? extentCx : 0))
  return kind === 'Tight'
    ? `tight-${side}`
    : kind === 'Through'
      ? `through-${side}`
      : `square-${side}`
}
