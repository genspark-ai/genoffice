import type { Editor } from '@tiptap/core'
import { NodeSelection } from '@tiptap/pm/state'
import type { ImageWrap, TextboxDisplay } from '@genoffice/docx-engine'
import { selectedBoxIndex } from './selected-box'
import { COMMIT_GEOMETRY } from './geometry-edit'
import {
  inlineParagraphOf,
  replacePictureRepresentation,
  runPictureWrapPatch,
  standaloneFloatOf,
  standalonePictureWrapPatch,
} from './picture-layout'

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
  if (box.bandBottomPx != null) return 'topBottom'
  if (box.floating) return 'front'
  return null
}

/** Wrap is the only thing this edits: geometry, position, text and fill stay untouched. */
function withWrapFields(box: TextboxDisplay, wrap: ImageWrap | null): TextboxDisplay {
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
): void {
  const boxes = editor.getAttributes('docProtected').textboxes as TextboxDisplay[]
  const index = selectedBoxIndex(editor.state)
  const textboxes = boxes.map((b, i) => (i === index ? box : b))
  editor
    .chain()
    .focus()
    .updateAttributes('docProtected', index === 0 ? { ...mirror, textboxes } : { textboxes })
    .run()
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

function commitWrap(editor: Editor, pos: number, attrs: Record<string, unknown>) {
  const { state, view } = editor
  const node = state.doc.nodeAt(pos)
  if (!node) return
  const tr = state.tr
  for (const [name, value] of Object.entries(attrs)) {
    if (node.attrs[name] !== value) tr.setNodeAttribute(pos, name, value)
  }
  if (tr.docChanged) view.dispatch(tr.setMeta(COMMIT_GEOMETRY, true))
  view.focus()
}

/** Commit page-positioned geometry for a picture in its own body paragraph. */
export function setStandalonePictureLayout(
  editor: Editor,
  attrs: Record<string, unknown>,
): boolean {
  const sel = editor.state.selection
  if (!(sel instanceof NodeSelection)) return false
  if (sel.node.type.name === 'docProtected' && sel.node.attrs.blockType === 'image') {
    commitWrap(editor, sel.from, attrs)
    return true
  }
  const $image = sel.$from
  const float = $image.depth === 1 ? standaloneFloatOf($image.parent) : undefined
  if (!float) return false
  const pos = $image.before()
  const tr = editor.state.tr
  replacePictureRepresentation(
    tr,
    pos,
    $image.after(),
    float.type.create({ ...float.attrs, ...attrs }),
  )
  editor.view.dispatch(
    tr.setSelection(NodeSelection.create(tr.doc, pos)).setMeta(COMMIT_GEOMETRY, true),
  )
  editor.view.focus()
  return true
}

/** Wrap Text on the selection: the shape's box model for a shape, the anchor attrs for an image. */
export function setFloatingWrap(editor: Editor, wrap: string | null): void {
  const sel = editor.state.selection
  if (sel instanceof NodeSelection && sel.node.type.name === 'docInlineImage') {
    if (wrap && setStandalonePictureLayout(editor, { imageWrap: wrap })) return
    commitWrap(editor, sel.from, runPictureWrapPatch(sel.node.attrs.wrap, wrap))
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
  if (sel instanceof NodeSelection && sel.node.type.name === 'docProtected') {
    const paragraph = wrap ? undefined : inlineParagraphOf(sel.node)
    if (paragraph) {
      const tr = editor.state.tr
      replacePictureRepresentation(tr, sel.from, sel.to, paragraph)
      editor.view.dispatch(
        tr.setSelection(NodeSelection.create(tr.doc, sel.from + 1)).setMeta(COMMIT_GEOMETRY, true),
      )
      editor.view.focus()
      return
    }
    commitWrap(editor, sel.from, standalonePictureWrapPatch(wrap))
    return
  }
  editor.chain().focus().updateAttributes('docProtected', standalonePictureWrapPatch(wrap)).run()
}

/** Rank of the selection: the shape's box rank, or imageZOrder for an image anchor. */
function currentZOrder(editor: Editor): number {
  const box = selectedShapeBox(editor)
  if (box) return Number(box.z ?? 0)
  return Number(editor.getAttributes('docProtected').imageZOrder ?? 0)
}

/** Ranks of every anchor in the document plus the selection's own; Word's to-front/to-back are document-global. */
function documentZOrders(editor: Editor, rank: number): number[] {
  const zs: number[] = [rank]
  editor.state.doc.descendants((n) => {
    if (n.type.name !== 'docProtected') return
    const boxes = n.attrs.textboxes as TextboxDisplay[] | undefined
    if (Array.isArray(boxes) && boxes.length > 0) {
      const box = boxes[0]
      if (box.floating || box.wrapSides || box.bandBottomPx != null) zs.push(Number(box.z ?? 0))
      return
    }
    if (n.attrs.imageWrap === 'front' || n.attrs.imageWrap === 'behind')
      zs.push(Number(n.attrs.imageZOrder ?? 0))
  })
  return zs
}

function setZOrder(editor: Editor, z: number): void {
  const box = selectedShapeBox(editor)
  if (box) {
    const next = boxWithZ(box, z)
    writeSelectedBox(editor, next, { imageWrap: shapeWrapOf(next), imageZOrder: z })
    return
  }
  const attrs: Record<string, unknown> = { imageZOrder: z }
  const wrap = editor.getAttributes('docProtected').imageWrap as string | null | undefined
  if (wrap !== 'front' && wrap !== 'behind') attrs.imageWrap = 'front'
  setStandalonePictureLayout(editor, attrs)
}

export function bringToFront(editor: Editor): void {
  setZOrder(editor, Math.max(...documentZOrders(editor, currentZOrder(editor))) + 1)
}

export function bringForward(editor: Editor): void {
  setZOrder(editor, currentZOrder(editor) + 1)
}

export function sendBackward(editor: Editor): void {
  setZOrder(editor, currentZOrder(editor) - 1)
}

export function sendToBack(editor: Editor): void {
  setZOrder(editor, Math.min(...documentZOrders(editor, currentZOrder(editor))) - 1)
}
