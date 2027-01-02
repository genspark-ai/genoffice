/**
 * Moving a text box or shape that text flows around. Its place on the canvas
 * (a float on one side, or rows of its own) follows from its offsets and the
 * text column, so a move works it out anew from the offsets it saves, with the
 * function that opens files.
 */
import type { Node as PmNode } from '@tiptap/pm/model'
import {
  boxFitsText,
  placeWrappedBox,
  sideAtOffset,
  textColumnEmu,
  type SectionSettings,
  type TextboxDisplay,
} from '@genoffice/docx-engine'
import { withWrapFields } from './floating-z-order'
import { wrapperColumnBox } from './obstacle-plan'

const EMU_PER_PX = 9525

type SectionLookup = (topIndex: number) => SectionSettings | null

let lookup: SectionLookup = () => null
/** the window names the section of each top-level block, as its page setup stands now */
export const setBoxSectionLookup = (next: SectionLookup | null): void => {
  lookup = next ?? (() => null)
}

/** the section of the body block at `pos`; null for one inside a table, or before a document is open */
export function boxSectionAt(doc: PmNode, pos: number): ReturnType<SectionLookup> {
  const $pos = doc.resolve(pos)
  return $pos.depth === 0 ? lookup($pos.index()) : null
}

/** How wide a box is drawn (px): one that fits its text by the stylesheet, whatever width is saved. */
export function drawnWidthPx(box: TextboxDisplay, dom: Node | null): number | undefined {
  const el = boxFitsText(box) && dom instanceof HTMLElement && dom.querySelector('.doc-textbox')
  return (el && parseFloat(getComputedStyle(el).width)) || box.widthPx
}

/** Where a box that fits its text is drawn (px from the column): it is held on the paper. */
export function drawnLeftPx(
  box: TextboxDisplay,
  dom: HTMLElement,
  widthPx = drawnWidthPx(box, dom) ?? 0,
  columnPx = dom.offsetWidth,
): number {
  const { marginLeft, marginRight } = wrapperColumnBox(dom, columnPx)
  const x = (box.offsetXEmu ?? 0) / EMU_PER_PX
  return Math.max(-marginLeft, Math.min(x, columnPx + marginRight - widthPx))
}

/** The node as a move across the page finds it: a box that fits its text starts from where it is drawn. */
export function atDrawnPlace(node: PmNode, dom: Node | null): PmNode {
  const boxes = node.attrs.textboxes as TextboxDisplay[] | null
  const box = boxes?.length === 1 && boxFitsText(boxes[0]) ? boxes[0] : null
  if (!box || !(dom instanceof HTMLElement)) return node
  const by = Math.round(drawnLeftPx(box, dom) * EMU_PER_PX) - (box.offsetXEmu ?? 0)
  return node.type.create({
    ...node.attrs,
    imageOffsetXEmu: Number(node.attrs.imageOffsetXEmu ?? box.offsetXEmu ?? 0) + by,
    textboxes: [{ ...box, offsetXEmu: (box.offsetXEmu ?? 0) + by }],
  })
}

/** the one box of a paragraph that text flows around, or that stands in the text's own line */
function wrappedBoxOf(attrs: Record<string, unknown>): TextboxDisplay | null {
  const boxes = attrs.textboxes as TextboxDisplay[] | null
  if (!Array.isArray(boxes) || boxes.length !== 1 || attrs.diagramDisplay) return null
  const [box] = boxes
  const free = box.noWrap || box.behind || box.grouped || box.pagePinned
  return free || attrs.imageWrap === 'front' || attrs.imageWrap === 'behind' ? null : box
}

/**
 * Where a wrapped box shows (px): from the left of the text column and the top
 * of its paragraph, drawn as `dom`. Null for any other object.
 */
function shownBoxPlace(
  attrs: Record<string, unknown>,
  section: SectionSettings,
  dom: HTMLElement,
  zoom: number,
): { x: number; y: number } | null {
  const box = wrappedBoxOf(attrs)
  if (!box) return null
  const column = textColumnEmu(section)
  const y = (box.offsetYEmu ?? 0) / EMU_PER_PX
  const edge = box.wrapEdgePx ?? 0
  // a float cannot rise above its paragraph
  if (boxFitsText(box) && (box.wrapSide || (box.floating && !box.pageRelX && !box.pageRelV)))
    return { x: drawnLeftPx(box, dom), y: box.wrapSide ? Math.max(0, y) : y }
  if (box.wrapSide === 'left') return { x: edge, y: Math.max(0, y) }
  if (box.wrapSide === 'right' && column !== undefined)
    return { x: column / EMU_PER_PX - (box.widthPx ?? 0) - edge, y: Math.max(0, y) }
  if (box.floating && !box.pageRelX && !box.pageRelV)
    return { x: (box.offsetXEmu ?? 0) / EMU_PER_PX, y }
  const drawn = dom.querySelector('.doc-textbox')?.getBoundingClientRect()
  const paper = dom.closest('.doc-page')
  if (column === undefined || !drawn || !paper) {
    const [x, y] = [attrs.imageOffsetXEmu, attrs.imageOffsetYEmu]
    return { x: Number(x ?? 0) / EMU_PER_PX, y: Number(y ?? 0) / EMU_PER_PX }
  }
  const columnLeft =
    paper.getBoundingClientRect().left + parseFloat(getComputedStyle(paper).paddingLeft) * zoom
  // less the frame of a selected paragraph and the margin a floating box keeps above it; a box
  // in the text's line is drawn with its whole paragraph shifted by the offsets
  return {
    x: (drawn.left - columnLeft) / zoom - dom.clientLeft,
    y:
      (drawn.top - dom.getBoundingClientRect().top) / zoom -
      dom.clientTop -
      (box.floating ? 2 : 0) +
      (dom.style.transform ? Number(attrs.imageOffsetYEmu ?? 0) / EMU_PER_PX : 0),
  }
}

/** a drag starts at this travel (px); less than it along one axis is a hand's shake */
const DRAG_START_PX = 3

/**
 * Where a wrapped box goes when it is dropped (dx, dy) px from where it shows.
 * A drag changes only the direction it went: the other offset stays as saved.
 * One above its paragraph is not where the box shows, so a shake keeps it too.
 */
export function droppedBoxPlace(
  attrs: Record<string, unknown>,
  section: SectionSettings,
  dom: HTMLElement,
  zoom: number,
  dx: number,
  dy: number,
): { x: number; y: number } | null {
  const box = wrappedBoxOf(attrs)
  const from = shownBoxPlace(attrs, section, dom, zoom)
  if (!box || !from) return null
  const x = box.offsetXEmu
  // measured from the page it is no offset from the paragraph
  const y = box.pageRelV ? undefined : box.offsetYEmu
  const hidden = !!box.wrapSide && y !== undefined && y < 0
  const level = dy === 0 || (hidden && Math.abs(dy) < DRAG_START_PX)
  return {
    x: dx === 0 && x !== undefined ? x / EMU_PER_PX : from.x + dx,
    y: level && y !== undefined ? y / EMU_PER_PX : from.y + dy,
  }
}

/** The attrs of a wrapped box put at (x, y) px: what reading the saved file gives. Null for any other object. */
export function movedBoxAttrs(
  attrs: Record<string, unknown>,
  x: number,
  y: number,
  section: SectionSettings,
): Record<string, unknown> | null {
  const was = wrappedBoxOf(attrs)
  if (!was) return null
  const xEmu = Math.round(x * EMU_PER_PX)
  const yEmu = Math.round(y * EMU_PER_PX)
  const kind = /^(?:topBottom|tight|through)/.exec(String(attrs.imageWrap ?? ''))?.[0] ?? 'square'
  // the saved width: what reading the file goes by, drawn or not
  const widthPx = was.widthPx ?? Number(attrs.imageWidthPx ?? 0)
  const heightPx = was.heightPx ?? (attrs.imageHeightPx as number | null) ?? undefined
  const dist = (side: string) =>
    (attrs[`imageWrapDist${side}Emu`] as number | null | undefined) ?? undefined
  const { pageRelX: _x, pageRelXFrom: _xf, pageRelV: _v, pageRelVFrom: _vf, ...rest } = was
  const box = withWrapFields({ ...rest, offsetXEmu: xEmu, offsetYEmu: yEmu }, null)
  placeWrappedBox(box, {
    topBottom: kind === 'topBottom',
    columnEmu: textColumnEmu(section),
    xEmu,
    widthEmu: widthPx * EMU_PER_PX,
    heightPx,
    band: 'below',
    besideXEmu: xEmu,
    distLEmu: dist('Left'),
    distREmu: dist('Right'),
    distTEmu: dist('Top'),
    distBEmu: dist('Bottom'),
  })
  return {
    ...attrs,
    textboxes: [box],
    imageWrap: kind === 'topBottom' ? kind : `${kind}-${sideAtOffset(xEmu, widthPx * EMU_PER_PX)}`,
    imageOffsetXEmu: xEmu,
    imageOffsetYEmu: yEmu,
    imagePosH: null,
    imagePosV: null,
    imageRelH: null,
    imageRelV: null,
    imageOffsetFrame: null,
  }
}
