// Reserved header/footer heights per section and variant: one probe path for
// the canvas slicer (single and multi-section) and the preview.
import type { HeaderFooter, HfImage, SectionInfo, SectionSettings } from '@genoffice/docx-engine'

import {
  hfBodyObstacles,
  hfFooterBodyObstacles,
  hfFooterRisePx,
  hfReservedHeightPx,
  hfStripGeom,
  type HfBodyObstacle,
} from './editor/hf-dom'
import { mirrorShiftPx, pageMargins } from './page-margins'
import { hfPartWidthPx, type HfReserved, type HfVariant } from './pagination-hf'
import { effectiveBottomPx, effectiveTopPx } from './pagination-sections'
import type { SectionHfHeights } from './pagination-types'

export type HfKind = 'header' | 'footer'

/** the strip a page lays out, plus the section it was picked from (Link to Previous) */
export interface HfStripSource {
  value: HeaderFooter | null
  images?: HfImage[]
  owner?: number
}

/** what decides which strips a page shows and how they stand on it */
export interface HfHeightOptions {
  titlePg: boolean
  evenOddHf: boolean
  legacyBands?: boolean
  mirrorMargins?: boolean
  /** number of the page that shows the first-page strips, when it is known up front */
  firstPageNo?: number
}

/** the number a section starts at: what it restarts at, or 1 for the document's first */
export function firstPageNoOf(secs: SectionInfo[], i = 0): number | undefined {
  return secs[i]?.pageNumberStart ?? (i === 0 ? 1 : undefined)
}

export function hfVariantHeightsPx(
  resolve: (kind: HfKind, variant: HfVariant) => HfStripSource,
  widthOf: (kind: HfKind, variant: HfVariant, owner?: number) => number,
  set: SectionSettings,
  { titlePg: firstOn, evenOddHf: evenOn, legacyBands, mirrorMargins, firstPageNo }: HfHeightOptions,
): SectionHfHeights {
  const geom = hfStripGeom(set, legacyBands)
  const px = (kind: HfKind, variant: HfVariant) => {
    const part = resolve(kind, variant)
    return hfReservedHeightPx(
      kind,
      part.value,
      widthOf(kind, variant, part.owner),
      part.images,
      geom,
    )
  }
  // even pages swap mirrored side margins (pageMargins), and a picture hung from a
  // margin goes with them. A variant that odd and even pages share is measured on
  // both, and all its pages keep clear of the higher one.
  const swapped = { ...geom, marginLeft: geom.marginRight, marginRight: geom.marginLeft }
  const pagesOf = (variant: HfVariant) => {
    if (!mirrorMargins) return [geom]
    if (variant === 'first' && firstPageNo !== undefined)
      return [firstPageNo % 2 === 0 ? swapped : geom]
    if (variant === 'first' || !evenOn) return [geom, swapped]
    return [variant === 'even' ? swapped : geom]
  }
  const rise = (variant: HfVariant, headerPx = 0, footerPx = 0) => {
    const { images } = resolve('footer', variant)
    const body = { top: effectiveTopPx(set, headerPx), bottom: effectiveBottomPx(set, footerPx) }
    return Math.max(...pagesOf(variant).map((page) => hfFooterRisePx(images, page, footerPx, body)))
  }
  const heights: SectionHfHeights = {
    headerPx: px('header', 'default'),
    footerPx: px('footer', 'default'),
    ...(firstOn
      ? { firstHeaderPx: px('header', 'first'), firstFooterPx: px('footer', 'first') }
      : {}),
    ...(evenOn ? { evenHeaderPx: px('header', 'even'), evenFooterPx: px('footer', 'even') } : {}),
  }
  const base = rise('default', heights.headerPx, heights.footerPx)
  const first = firstOn ? rise('first', heights.firstHeaderPx, heights.firstFooterPx) : 0
  const even = evenOn ? rise('even', heights.evenHeaderPx, heights.evenFooterPx) : 0
  return {
    ...heights,
    ...(base ? { footerRisePx: base } : {}),
    ...(first ? { firstFooterRisePx: first } : {}),
    ...(even ? { evenFooterRisePx: even } : {}),
  }
}

/** per-section heights for sectionGeoms; a lone section follows the live titlePg toggle */
export function sectionHfHeights(
  secs: SectionInfo[],
  resolve: (sectionIndex: number, kind: HfKind, variant: HfVariant) => HfStripSource,
  opts: HfHeightOptions,
): SectionHfHeights[] {
  return secs.map((s, i) =>
    hfVariantHeightsPx(
      (kind, variant) => resolve(i, kind, variant),
      (kind, variant, owner) => hfPartWidthPx(secs, i, kind, variant, owner),
      s.settings,
      {
        ...opts,
        titlePg: secs.length === 1 ? opts.titlePg : !!s.titlePg,
        firstPageNo: firstPageNoOf(secs, i),
      },
    ),
  )
}

/**
 * Header and footer drawings a page's body lines flow beside: y from the page's
 * body top, x from the canvas's text column (the section's odd-page left margin),
 * which is what the wrap pass adds back. The page's own side margins place the
 * drawing; on an even page with mirrored margins its blocks are compared where
 * they are drawn, moved by mirrorShiftPx, so the rectangles move with them.
 */
export function hfPageBodyObstacles(
  images: { header?: readonly HfImage[]; footer?: readonly HfImage[] },
  set: SectionSettings,
  page: { pageNo: number; hf: HfReserved },
  opts: { mirrorMargins?: boolean; legacyBands?: boolean } = {},
): HfBodyObstacle[] {
  const mirror = !!opts.mirrorMargins
  const side = pageMargins(set, page.pageNo, mirror)
  const geom = hfStripGeom(
    { ...set, marginLeft: side.left, marginRight: side.right },
    opts.legacyBands,
  )
  const body = {
    top: effectiveTopPx(set, page.hf.headerPx),
    bottom: effectiveBottomPx(set, page.hf.footerPx),
  }
  const dx = mirrorShiftPx(set, page.pageNo, mirror)
  return [
    ...hfBodyObstacles(images.header, geom, body.top),
    ...hfFooterBodyObstacles(images.footer, geom, page.hf.footerPx, body),
  ].map((o) => (dx ? { ...o, left: o.left + dx, right: o.right + dx } : o))
}
