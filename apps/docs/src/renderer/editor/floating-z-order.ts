import type { ChainedCommands, Editor } from '@tiptap/core'
import type { Node as PmNode } from '@tiptap/pm/model'
import { NodeSelection, type EditorState, type Transaction } from '@tiptap/pm/state'
import type { ImageWrap, TextboxDisplay } from '@genoffice/docx-engine'
import { pictureCanEnterLine, pictureParagraphAttrs, pictureRunAttrs } from './inline-drawing-run'
import { selectedBoxIndex } from './selected-box'

const EMU_PER_PX = 9525

// ---- shape box-model mapping (pure, unit-tested) ----

/**
 * imageWrap mirror for a shape the user put back in line: the attr's null default
 * also means "untouched", and a freshly inserted shape's anchor must still save.
 */
export const SHAPE_INLINE_WRAP = 'inline'

/** The wrap mode a shape's box represents, as the Wrap Text dropdown spells it. */
export function shapeWrapOf(box: TextboxDisplay): ImageWrap | null {
  if (box.behind) return 'behind'
  if (box.wrapSide === 'left') return 'square-left'
  if (box.wrapSide === 'right') return 'square-right'
  if (box.bandBottomPx != null || box.pageBand) return 'topBottom'
  if (box.floating) return 'front'
  return null
}

/** Wrap is the only thing this edits: geometry, position, text and fill stay untouched. */
export function withWrapFields(box: TextboxDisplay, wrap: ImageWrap | null): TextboxDisplay {
  const next: TextboxDisplay = { ...box }
  delete next.floating
  delete next.behind
  delete next.noWrap
  delete next.wrapSides
  delete next.wrapDistPx
  delete next.wrapSide
  delete next.wrapEdgePx
  delete next.wrapGapPx
  delete next.bandTopPx
  delete next.bandBottomPx
  delete next.bandOverflow
  delete next.bandBeside
  delete next.pageBand
  if (wrap === 'front') return { ...next, floating: true, noWrap: true }
  if (wrap === 'behind') return { ...next, floating: true, behind: true, noWrap: true }
  if (wrap === 'square-left' || wrap === 'square-right') {
    return {
      ...next,
      wrapSides: true,
      wrapSide: wrap === 'square-left' ? 'left' : 'right',
      wrapEdgePx: box.wrapEdgePx ?? 0,
      wrapGapPx: box.wrapGapPx ?? 12,
    }
  }
  if (wrap === 'topBottom' && box.pageBand) return { ...next, floating: true, pageBand: true }
  if (wrap === 'topBottom') {
    const top = box.bandTopPx ?? Math.round((box.offsetYEmu ?? 0) / EMU_PER_PX)
    const bottom = box.bandBottomPx ?? top + (box.heightPx ?? 0)
    return { ...next, floating: true, bandTopPx: top, bandBottomPx: bottom }
  }
  return next
}

/** Apply a rank to a shape box; an in-flow box floats in front first so the rank is visible (Word parity). */
export function boxWithZ(box: TextboxDisplay, z: number): TextboxDisplay {
  const next = { ...box, z }
  // a banded box already floats; a side-wrapped one keeps its CSS float, so
  // its rank only paints once the box is front/behind (Word keeps the wrap)
  if (box.wrapSides || box.bandBottomPx != null) return next
  if (!box.floating) return { ...next, floating: true, behind: false, noWrap: true }
  return next
}

// ---- commands ----

/** The addressed box of the selected node (the pressed one in a multi-drawing paragraph). */
function selectedShapeBox(editor: Editor): TextboxDisplay | null {
  const boxes = editor.getAttributes('docProtected').textboxes as TextboxDisplay[] | null
  if (!Array.isArray(boxes) || boxes.length === 0) return null
  return boxes[selectedBoxIndex(editor.state)] ?? null
}

/**
 * Write the addressed box back. The node-attr mirror (dropdown + save-path
 * compatibility) belongs to the first box only: the save path reads it for
 * the paragraph anchor the first drawing owns.
 */
function writeSelectedBox(
  editor: Editor,
  box: TextboxDisplay,
  mirror: Record<string, unknown>,
  displaced: Displaced | null = null,
): void {
  const boxes = editor.getAttributes('docProtected').textboxes as TextboxDisplay[]
  const index = selectedBoxIndex(editor.state)
  const at = editor.state.selection.from
  const moved = (i: number): boolean => !!displaced?.sites.some((s) => s.pos === at && s.box === i)
  const textboxes = boxes.map((b, i) =>
    i === index ? box : moved(i) ? { ...b, z: displaced!.z } : b,
  )
  const attrs: Record<string, unknown> = index === 0 ? { ...mirror, textboxes } : { textboxes }
  if (index !== 0 && moved(0)) attrs.imageZOrder = displaced!.z
  withDisplaced(editor, displaced).focus().updateAttributes('docProtected', attrs).run()
}

/** tight/through have no box representation: the nearest renderable mode keeps text beside the shape. */
function normalizedShapeWrap(wrap: string | null): ImageWrap | null | undefined {
  if (
    wrap === null ||
    wrap === 'front' ||
    wrap === 'behind' ||
    wrap === 'topBottom' ||
    wrap === 'square-left' ||
    wrap === 'square-right'
  )
    return wrap
  if (wrap === 'tight-left' || wrap === 'through-left') return 'square-left'
  if (wrap === 'tight-right' || wrap === 'through-right') return 'square-right'
  return undefined
}

const RASTER_SRC = /^data:image\/(?:png|jpeg|gif);base64,/

/** a picture block put in this session: nothing of it is in the file, so a new picture in a line holds all of it */
function newPictureRun(node: PmNode): Record<string, unknown> | null {
  const a = node.attrs
  if (a.docxIndex != null || !RASTER_SRC.test(String(a.imageDataUrl ?? ''))) return null
  if (a.imageCrop || a.imageBorder || a.imageEffects || a.imageFillRect || a.imageMetafile)
    return null
  if (a.imageReplace || a.linkXml) return null
  return {
    dataUrl: a.imageDataUrl,
    vector: a.imageVector ?? null,
    widthPx: Number(a.imageWidthPx),
    heightPx: Number(a.imageHeightPx),
    altText: a.imageAlt ?? null,
    link: a.imageLink ?? null,
    hlink: a.imageHlink ?? null,
    rotDeg: a.imageRotDeg ?? null,
    flipH: !!a.imageFlipH,
    flipV: !!a.imageFlipV,
  }
}

/**
 * In Line with Text on a floating picture block: the picture becomes a
 * character of its own paragraph, which the block stood for, and stays
 * selected. A picture from the file goes as its own drawing run and the
 * paragraph keeps its style, alignment, indents, spacing and place in the
 * file. Null for a block whose picture a run does not hold: it stays a block.
 */
function blockPictureInLine(state: EditorState, pos: number, node: PmNode): Transaction | null {
  const a = node.attrs
  const { docParagraph, docInlineImage } = state.schema.nodes
  if (node.type.name !== 'docProtected' || a.blockType !== 'image' || !a.imageWrap) return null
  if (!docParagraph || !docInlineImage || a.blockRevision || a.textboxes) return null
  if (!Number(a.imageWidthPx) || !Number(a.imageHeightPx)) return null
  const run = pictureCanEnterLine(node) ? pictureRunAttrs(a) : newPictureRun(node)
  if (!run) return null
  const paragraph = docParagraph.create(
    {
      docxIndex: a.docxIndex ?? null,
      docxEpoch: a.docxIndex != null ? (a.docxEpoch ?? null) : null,
      styleId: a.styleId ?? null,
      ...pictureParagraphAttrs(a, !!a.pageBreakBefore),
    },
    docInlineImage.create(run),
  )
  const tr = state.tr.replaceWith(pos, pos + node.nodeSize, paragraph)
  return tr.setSelection(NodeSelection.create(tr.doc, pos + 1))
}

/** Wrap Text on the selection: the shape's box model for a shape, the anchor attrs for an image. */
export function setFloatingWrap(editor: Editor, wrap: string | null): void {
  const { state, view } = editor
  const sel = state.selection
  if (sel instanceof NodeSelection && sel.node.type.name === 'docInlineImage') {
    // a run picture wraps through its own node; entering or leaving the flow
    // drops the old placement, so it starts at its column edge
    const attrs: Record<string, unknown> = { ...sel.node.attrs, wrap }
    if (!wrap || !sel.node.attrs.wrap) {
      Object.assign(attrs, {
        offsetXEmu: null,
        offsetYEmu: null,
        relH: null,
        relV: null,
        lineCenterV: false,
      })
    }
    const tr = state.tr.setNodeMarkup(sel.from, undefined, attrs)
    view.dispatch(tr.setSelection(NodeSelection.create(tr.doc, sel.from)))
    view.focus()
    return
  }
  const box = selectedShapeBox(editor)
  if (box) {
    const mode = normalizedShapeWrap(wrap)
    if (mode === undefined) return
    writeSelectedBox(editor, withWrapFields(box, mode), {
      imageWrap: mode ?? SHAPE_INLINE_WRAP,
    })
    return
  }
  if (wrap === null && sel instanceof NodeSelection) {
    const inLine = blockPictureInLine(state, sel.from, sel.node)
    if (inLine) {
      view.dispatch(inLine)
      view.focus()
      return
    }
  }
  // an inline image drops its floating-position attrs (the existing image behaviour)
  const cleared =
    wrap === null
      ? { imagePosH: null, imagePosV: null, imageOffsetXEmu: null, imageOffsetYEmu: null }
      : {}
  editor
    .chain()
    .focus()
    .updateAttributes('docProtected', { imageWrap: wrap, ...cleared })
    .run()
}

/** the selected floating picture among text, which keeps its rank on its own node */
function selectedRunPicture(
  editor: Editor,
): { pos: number; attrs: Record<string, unknown> } | null {
  const sel = editor.state.selection
  if (!(sel instanceof NodeSelection) || sel.node.type.name !== 'docInlineImage') return null
  return sel.node.attrs.wrap ? { pos: sel.from, attrs: sel.node.attrs } : null
}

/** Rank of the selection: the shape's box rank, a run picture's zOrder, or imageZOrder for an image anchor. */
function currentZOrder(editor: Editor): number {
  const run = selectedRunPicture(editor)
  if (run) return Number(run.attrs.zOrder ?? 0)
  const box = selectedShapeBox(editor)
  if (box) return Number(box.z ?? 0)
  return Number(editor.getAttributes('docProtected').imageZOrder ?? 0)
}

interface RankSite {
  pos: number
  kind: 'run' | 'box' | 'block'
  box: number
  z: number
}

interface Displaced {
  sites: RankSite[]
  z: number
}

function rankSites(editor: Editor): RankSite[] {
  const sites: RankSite[] = []
  editor.state.doc.descendants((n, pos) => {
    if (n.type.name === 'docInlineImage' && n.attrs.wrap)
      sites.push({ pos, kind: 'run', box: 0, z: Number(n.attrs.zOrder ?? 0) })
    if (n.type.name !== 'docProtected') return
    const boxes = n.attrs.textboxes as TextboxDisplay[] | undefined
    if (Array.isArray(boxes) && boxes.length > 0) {
      boxes.forEach((box, i) => {
        if (box.floating || box.wrapSides || box.bandBottomPx != null)
          sites.push({ pos, kind: 'box', box: i, z: Number(box.z ?? 0) })
      })
      return
    }
    // a picture text wraps around has a rank in the file like one in front of the text
    if (n.attrs.imageWrap && n.attrs.imageWrap !== SHAPE_INLINE_WRAP)
      sites.push({ pos, kind: 'block', box: 0, z: Number(n.attrs.imageZOrder ?? 0) })
  })
  return sites
}

/** Ranks of every anchor in the document plus the selection's own; Word's to-front/to-back are document-global. */
function documentZOrders(editor: Editor, rank: number): number[] {
  return [rank, ...rankSites(editor).map((s) => s.z)]
}

/** Give the displaced objects their rank; boxes of the selected node are left to writeSelectedBox. */
function displaceOn(tr: Transaction, displaced: Displaced | null, selectedBoxesAt: number): void {
  for (const site of displaced?.sites ?? []) {
    if (site.kind === 'run') tr.setNodeAttribute(site.pos, 'zOrder', displaced!.z)
    else if (site.kind === 'block') tr.setNodeAttribute(site.pos, 'imageZOrder', displaced!.z)
    else if (site.pos !== selectedBoxesAt) {
      const boxes = tr.doc.nodeAt(site.pos)!.attrs.textboxes as TextboxDisplay[]
      tr.setNodeAttribute(
        site.pos,
        'textboxes',
        boxes.map((b, i) => (i === site.box ? { ...b, z: displaced!.z } : b)),
      )
      if (site.box === 0) tr.setNodeAttribute(site.pos, 'imageZOrder', displaced!.z)
    }
  }
}

function withDisplaced(editor: Editor, displaced: Displaced | null): ChainedCommands {
  const sel = editor.state.selection
  const boxesAt = sel instanceof NodeSelection && sel.node.attrs.textboxes ? sel.from : -1
  return editor.chain().command(({ tr }) => {
    displaceOn(tr, displaced, boxesAt)
    return true
  })
}

function setZOrder(editor: Editor, z: number, displaced: Displaced | null = null): void {
  const run = selectedRunPicture(editor)
  if (run) {
    // the wrap stays, as in Word: a rank paints once the picture is in front of or behind text
    const { state, view } = editor
    const tr = state.tr.setNodeMarkup(run.pos, undefined, { ...run.attrs, zOrder: z })
    displaceOn(tr, displaced, -1)
    view.dispatch(tr.setSelection(NodeSelection.create(tr.doc, run.pos)))
    view.focus()
    return
  }
  const box = selectedShapeBox(editor)
  if (box) {
    const next = boxWithZ(box, z)
    writeSelectedBox(editor, next, { imageWrap: shapeWrapOf(next), imageZOrder: z }, displaced)
    return
  }
  const attrs: Record<string, unknown> = { imageZOrder: z }
  const wrap = editor.getAttributes('docProtected').imageWrap as string | null | undefined
  if (wrap !== 'front' && wrap !== 'behind') attrs.imageWrap = 'front'
  withDisplaced(editor, displaced).focus().updateAttributes('docProtected', attrs).run()
}

export function bringToFront(editor: Editor): void {
  setZOrder(editor, Math.max(...documentZOrders(editor, currentZOrder(editor))) + 1)
}

/**
 * One step: past the nearest rank on that side. Word spaces the ranks it
 * writes far apart, so a step of one rank would cross nothing in a file Word
 * wrote. With no free rank just past the neighbour the two exchange ranks, so
 * the step never lands on a third object's rank.
 */
function step(editor: Editor, dir: 1 | -1): void {
  const rank = currentZOrder(editor)
  const sites = rankSites(editor)
  const beyond = sites.map((s) => s.z).filter((z) => (z - rank) * dir > 0)
  if (beyond.length === 0) return setZOrder(editor, rank + dir)
  const nearest = dir > 0 ? Math.min(...beyond) : Math.max(...beyond)
  if (!beyond.includes(nearest + dir)) return setZOrder(editor, nearest + dir)
  setZOrder(editor, nearest, { sites: sites.filter((s) => s.z === nearest), z: rank })
}

export function bringForward(editor: Editor): void {
  step(editor, 1)
}

export function sendBackward(editor: Editor): void {
  step(editor, -1)
}

export function sendToBack(editor: Editor): void {
  setZOrder(editor, Math.min(...documentZOrders(editor, currentZOrder(editor))) - 1)
}
