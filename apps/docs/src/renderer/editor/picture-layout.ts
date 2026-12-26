import { anchorFramesOf } from '@genoffice/docx-engine'
import type { EditorView } from '@tiptap/pm/view'
import { turnOverhangPx } from './image-rotation'
import { pageFrame, pageZoom } from './object-align'
import { alongRoom } from './page-place'

const EMU_PER_PX = 9525
/** the gap the page draws beside a wrapped picture whose anchor names none (Word's 0.13 in) */
const DEFAULT_SIDE_DIST_EMU = 114300

export type FrameH = 'column' | 'margin' | 'page'
export type FrameV = 'paragraph' | 'line' | 'margin' | 'page'
export type WrapDistSide = 'top' | 'bottom' | 'left' | 'right'

/** where each frame starts on the anchor's page, px from the paper's corner; null: the axis keeps its frame */
export interface FrameOrigins {
  h: Record<FrameH, number> | null
  v: Record<Exclude<FrameV, 'line'>, number> | null
}

export const NO_FRAME_ORIGINS: FrameOrigins = { h: null, v: null }

export interface PictureLayoutFacts {
  inline: boolean
  wrap: string | null
  widthPx: number
  heightPx: number
  rotDeg: number
  offsetYEmu: number | null
  relV: string | null
  frame: { h: string; v: string }
  lineCenterV: boolean
  banded: boolean
}

export function pictureLayoutFacts(
  inline: boolean,
  a: Record<string, unknown>,
): PictureLayoutFacts {
  const wrap = ((inline ? a.wrap : a.imageWrap) as string | null) ?? null
  const y = inline ? a.offsetYEmu : a.imageOffsetYEmu
  return {
    inline,
    wrap,
    widthPx: Number(inline ? a.widthPx : a.imageWidthPx) || 0,
    heightPx: Number(inline ? a.heightPx : a.imageHeightPx) || 0,
    rotDeg: Number(inline ? a.rotDeg : a.imageRotDeg) || 0,
    offsetYEmu: y != null ? Number(y) : null,
    relV: ((inline ? a.relV : a.imageRelV) as string | null) ?? null,
    frame: pictureFrames(inline, a),
    lineCenterV: inline && !!a.lineCenterV,
    banded:
      !inline &&
      a.imageBand === true &&
      /-(?:left|right)$/.test(wrap ?? '') &&
      a.imageOffsetXEmu != null,
  }
}

/**
 * Text stands on one side of a wrapped picture, so the far side has nothing to
 * keep away; a vertical offset places the picture and wins over the distance
 * above it. Tight and through follow Word, which offers the sides only.
 */
export function honouredWrapDistSides(facts: PictureLayoutFacts): WrapDistSide[] {
  const side = /^(square|tight|through)-(left|right)$/.exec(facts.wrap ?? '')
  if (!side && facts.wrap !== 'topBottom') return []
  if (facts.banded) return ['bottom']
  const out: WrapDistSide[] = []
  const outlined = side && side[1] !== 'square'
  const placedV =
    !!facts.offsetYEmu ||
    facts.relV === 'page' ||
    facts.relV === 'margin' ||
    facts.lineCenterV ||
    turnOverhangPx(facts.widthPx, facts.heightPx, facts.rotDeg).y !== 0
  if (!outlined && !placedV) out.push('top')
  if (!outlined) out.push('bottom')
  if (side) out.push(side[2] === 'left' ? 'right' : 'left')
  return out
}

const DIST_ATTR: Record<WrapDistSide, [inline: string, block: string]> = {
  top: ['wrapDistTopEmu', 'imageWrapDistTopEmu'],
  bottom: ['wrapDistBottomEmu', 'imageWrapDistBottomEmu'],
  left: ['wrapDistLeftEmu', 'imageWrapDistLeftEmu'],
  right: ['wrapDistRightEmu', 'imageWrapDistRightEmu'],
}

export const wrapDistAttr = (inline: boolean, side: WrapDistSide): string =>
  DIST_ATTR[side][inline ? 0 : 1]

export function shownWrapDistPx(
  facts: PictureLayoutFacts,
  a: Record<string, unknown>,
): Partial<Record<WrapDistSide, number>> {
  const out: Partial<Record<WrapDistSide, number>> = {}
  for (const side of honouredWrapDistSides(facts)) {
    const own = a[wrapDistAttr(facts.inline, side)]
    const fallback = side === 'left' || side === 'right' ? DEFAULT_SIDE_DIST_EMU : 0
    out[side] = (own != null ? Number(own) : fallback) / EMU_PER_PX
  }
  return out
}

const OFFERED_H: readonly string[] = ['column', 'margin', 'page'] satisfies FrameH[]
const OFFERED_V: readonly string[] = ['paragraph', 'margin', 'page']

export const isOfferedFrameH = (frame: string): frame is FrameH => OFFERED_H.includes(frame)
export const isOfferedFrameV = (frame: string): frame is Exclude<FrameV, 'line'> =>
  OFFERED_V.includes(frame)

/** The rel attrs name the page and the margin only: a frame the page does not lay out is read off the file and left alone. */
export function pictureFrames(
  inline: boolean,
  a: Record<string, unknown>,
): { h: string; v: string } {
  const file =
    (inline
      ? anchorFramesOf(String(a.xml ?? ''))
      : (a.imageFileFrame as { h?: string; v?: string } | null)) ?? {}
  const relH = inline ? a.relH : a.imageRelH
  const relV = inline ? a.relV : a.imageRelV
  return {
    h:
      file.h && !isOfferedFrameH(file.h)
        ? file.h
        : relH === 'page' || relH === 'margin'
          ? relH
          : 'column',
    v:
      file.v && !isOfferedFrameV(file.v)
        ? file.v
        : relV === 'page' || relV === 'margin' || relV === 'line'
          ? relV
          : 'paragraph',
  }
}

// the column and the paragraph are the unnamed defaults
export const relAttrOf = (frame: FrameH | FrameV): string | null =>
  frame === 'column' || frame === 'paragraph' ? null : frame

export function restatedOffset<F extends string>(
  offsetPx: number,
  from: F,
  to: F,
  origins: Partial<Record<F, number>> | null,
): number | null {
  if (from === to) return offsetPx
  const a = origins?.[from]
  const b = origins?.[to]
  if (a === undefined || b === undefined) return null
  return offsetPx + a - b
}

/**
 * A side-wrapped picture in a run of text is a float starting at its anchor
 * line, which a page position cannot lift: only one in front of or behind the
 * text changes its vertical frame. The paginator shifts a picture block.
 */
export function restatableAxes(facts: PictureLayoutFacts): { h: boolean; v: boolean } {
  if (!facts.wrap || facts.banded) return { h: false, v: false }
  const overlay = facts.wrap === 'front' || facts.wrap === 'behind'
  return {
    h: isOfferedFrameH(facts.frame.h),
    v: isOfferedFrameV(facts.frame.v) && !facts.lineCenterV && (overlay || !facts.inline),
  }
}

/**
 * The offsets, in its own frames, of a floating picture placed without any: at a preset place,
 * or where its wrap puts it (the side of the text column, or its middle). Null where the page
 * does not say, as below.
 */
export function placedOffsetPx(view: EditorView, pos: number): { x: number; y: number } | null {
  const node = view.state.doc.nodeAt(pos)
  if (!node) return null
  const inline = node.type.name === 'docInlineImage'
  const facts = pictureLayoutFacts(inline, node.attrs)
  const { wrap, frame, widthPx, heightPx } = facts
  if (!wrap) return null
  const host = view.nodeDOM(inline ? view.state.doc.resolve(pos).before() : pos)
  if (!(host instanceof HTMLElement) || host.parentElement?.closest('td, th')) return null
  const zoom = pageZoom()
  const rect = host.getBoundingClientRect()
  const at = { left: rect.left, top: rect.top, width: 0, height: 0 }
  const h = pageFrame(view, at, frame.h !== 'page', zoom)
  const v = pageFrame(view, at, frame.v !== 'page', zoom)
  if (!h || !v) return null
  const { imagePosH, imagePosV } = node.attrs
  const ownX = inline ? node.attrs.offsetXEmu : node.attrs.imageOffsetXEmu
  const side = wrap.endsWith('-right') ? 'right' : wrap === 'topBottom' ? 'center' : 'left'
  return {
    x:
      ownX != null
        ? Number(ownX) / EMU_PER_PX
        : alongRoom(imagePosH ?? side, h.width / zoom - widthPx),
    y:
      facts.offsetYEmu != null
        ? facts.offsetYEmu / EMU_PER_PX
        : alongRoom(imagePosV, v.height / zoom - heightPx),
  }
}

/**
 * Left out where the page does not say: a table cell (Word measures from the
 * cell), a header or footer, and a block the page shifted sideways (a later
 * text column, a narrower page), whose column edge is not the margin.
 */
export function measureFrameOrigins(view: EditorView, pos: number): FrameOrigins {
  const node = view.state.doc.nodeAt(pos)
  if (!node) return NO_FRAME_ORIGINS
  const inline = node.type.name === 'docInlineImage'
  const facts = pictureLayoutFacts(inline, node.attrs)
  const axes = restatableAxes(facts)
  const host = view.nodeDOM(inline ? view.state.doc.resolve(pos).before() : pos)
  if (!(host instanceof HTMLElement) || !view.dom.contains(host)) return NO_FRAME_ORIGINS
  if (host.parentElement?.closest('td, th')) return NO_FRAME_ORIGINS
  const zoom = pageZoom()
  const rect = host.getBoundingClientRect()
  if (!(rect.width > 0)) return NO_FRAME_ORIGINS
  // the paragraph's top as the offset counts from it: what the page shifted the host by is taken back
  const overlay = facts.wrap === 'front' || facts.wrap === 'behind'
  const hostLead = Math.max(0, parseFloat(getComputedStyle(host).marginTop) || 0)
  const own = inline ? view.nodeDOM(pos) : null
  const img =
    own instanceof HTMLElement ? (own.matches('img') ? own : own.querySelector('img')) : null
  const pinned = img?.style.getPropertyValue('--anchor-before')
  const lead = inline ? (pinned ? parseFloat(pinned) || 0 : hostLead) : overlay ? 0 : hostLead
  const top = rect.top - lead * zoom
  const at = { left: rect.left, top, width: 0, height: 0 }
  const paper = pageFrame(view, at, false, zoom)
  const body = pageFrame(view, at, true, zoom)
  if (!paper || !body) return NO_FRAME_ORIGINS
  let block: HTMLElement = host
  while (block.parentElement && block.parentElement !== view.dom) block = block.parentElement
  const shift = (name: string) => parseFloat(getComputedStyle(block).getPropertyValue(name)) || 0
  const shifted = shift('--col-dx') !== 0 || shift('--page-cx') !== 0
  const marginX = (body.left - paper.left) / zoom
  return {
    h: axes.h && !shifted ? { column: marginX, margin: marginX, page: 0 } : null,
    v: axes.v
      ? {
          paragraph: (top - paper.top) / zoom,
          margin: (body.top - paper.top) / zoom,
          page: 0,
        }
      : null,
  }
}
