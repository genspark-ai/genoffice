import { Fragment, Slice, type Node as PmNode } from '@tiptap/pm/model'
import type { EditorState, Transaction } from '@tiptap/pm/state'
import { NodeSelection, Plugin, PluginKey } from '@tiptap/pm/state'
import { Decoration, DecorationSet, type EditorView } from '@tiptap/pm/view'
import type { TextboxDisplay } from '@genoffice/docx-engine'
import { shapeWrapOf } from './floating-z-order'
import { selectBoxAt, selectedBoxIndex } from './selected-box'

/** what a moved shape's offsets measure from, per axis */
export interface OffsetFrame {
  h: 'page' | 'margin' | 'column'
  v: 'page' | 'margin' | 'paragraph'
}

/** a group member's box inside its group, px */
export interface GroupBox {
  x: number
  y: number
  w: number
  h: number
}

/** what a child of a group taken apart is saved from, in place of a block of the file */
export interface GroupMemberSource {
  xml: string
  /** the boxes as `xml` holds them: what an edit is told from */
  boxes: TextboxDisplay[]
  /** the anchor's offsets, EMU */
  xEmu: number
  yEmu: number
  /** carried behind a paragraph of text (a shape that left a table cell with it), not behind another drawing */
  behindText?: boolean
}

/**
 * Several floating objects selected at once (Word: Shift+click). The node
 * selection stays the primary object, so everything that edits "the selected
 * object" keeps working; the others ride along here.
 */
interface ObjectSelectState {
  primary: number
  /** the drawing the primary was when it is one of several in its paragraph: another one pressed there ends the selection */
  primaryBox: number | null
  extras: ObjectUnit[]
  /**
   * The other objects of a drag in progress. A drop can move the dragged
   * object's node, which ends the selection; these keep following the
   * document so the drop can take them along.
   */
  held: ObjectUnit[]
}

/**
 * One selected object: a node, or one drawing (`box`, its index among the
 * node's boxes) of a paragraph that anchors several, which the page holds as
 * one node.
 */
export interface ObjectUnit {
  pos: number
  box: number | null
}

export const sameUnit = (a: ObjectUnit, b: ObjectUnit): boolean =>
  a.pos === b.pos && a.box === b.box

const key = new PluginKey<ObjectSelectState | null>('docObjectMultiSelect')

/** the boxes of a group read from the file: one anchor places them all */
export const isFileGroup = (boxes: TextboxDisplay[]): boolean =>
  boxes.length > 0 && boxes.every((box) => box.grouped)

/** a picture, shape, text box or group that floats: the only objects Word selects together */
export function isFloatingObject(node: PmNode | null | undefined): boolean {
  if (!node) return false
  if (node.type.name === 'docInlineImage') return !!node.attrs.wrap && !node.attrs.rule
  if (node.type.name !== 'docProtected') return false
  const boxes = node.attrs.textboxes as TextboxDisplay[] | null
  // drawings sharing a paragraph each keep their own anchor: the node is not one object
  if (Array.isArray(boxes) && boxes.length > 0)
    return (boxes.length === 1 || isFileGroup(boxes)) && shapeWrapOf(boxes[0]) !== null
  return node.attrs.blockType === 'image' && !!node.attrs.imageWrap
}

/** one drawing among those of its paragraph: it floats on an anchor of its own */
export function isSharedDrawing(node: PmNode | null | undefined, box: number): boolean {
  if (node?.type.name !== 'docProtected') return false
  const boxes = node.attrs.textboxes as TextboxDisplay[] | null
  if (!Array.isArray(boxes) || boxes.length < 2 || isFileGroup(boxes)) return false
  return !!boxes[box]?.floating && !boxes[box].grouped
}

const isUnit = (doc: PmNode, unit: ObjectUnit): boolean =>
  unit.box === null
    ? isFloatingObject(doc.nodeAt(unit.pos))
    : isSharedDrawing(doc.nodeAt(unit.pos), unit.box)

/** `box` of the node at `pos` as a unit of the selection; null when it is not an object selected with others */
export function objectUnitAt(doc: PmNode, pos: number, box: number | null): ObjectUnit | null {
  const node = doc.nodeAt(pos)
  if (isFloatingObject(node)) return { pos, box: null }
  return box !== null && isSharedDrawing(node, box) ? { pos, box } : null
}

/** where the selection's node stands when it is an object, or holds the drawings of a shared paragraph */
function primaryPosOf(state: EditorState): number | null {
  const sel = state.selection
  if (!(sel instanceof NodeSelection)) return null
  if (isFloatingObject(sel.node)) return sel.from
  const boxes = sel.node.attrs.textboxes as TextboxDisplay[] | null
  return Array.isArray(boxes) && boxes.some((_, i) => isSharedDrawing(sel.node, i))
    ? sel.from
    : null
}

function primaryOf(state: EditorState): ObjectUnit | null {
  const pos = primaryPosOf(state)
  if (pos === null) return null
  return objectUnitAt(state.doc, pos, selectedBoxIndex(state))
}

/** the objects riding along with `primary`; null when the selection has moved on from them */
function ridingWith(state: EditorState, primary: ObjectUnit): ObjectSelectState | null {
  const s = key.getState(state)
  return s && s.primary === primary.pos && s.primaryBox === primary.box ? s : null
}

/**
 * The selected objects, the primary one first; empty when the selection is
 * not on one. A drawing pressed among those of its paragraph is one, alone or
 * with others.
 */
export function selectedObjectUnits(state: EditorState): ObjectUnit[] {
  const primary = primaryOf(state)
  if (primary === null) return []
  const s = ridingWith(state, primary)
  return s ? [primary, ...s.extras.filter((unit) => !sameUnit(unit, primary))] : [primary]
}

/** the selected floating objects that are nodes of their own, the primary one first */
export function selectedObjectPositions(state: EditorState): number[] {
  return selectedObjectUnits(state).flatMap((unit) => (unit.box === null ? [unit.pos] : []))
}

/** Selects `units` together, the first as the primary object. */
export function setObjectUnits(tr: Transaction, units: ObjectUnit[]): Transaction {
  const [primary, ...extras] = units
  if (primary === undefined) return tr.setMeta(key, null)
  const selected =
    primary.box === null
      ? tr.setSelection(NodeSelection.create(tr.doc, primary.pos))
      : selectBoxAt(tr, primary.pos, primary.box)
  return selected.setMeta(
    key,
    extras.length > 0 ? { primary: primary.pos, primaryBox: primary.box, extras, held: [] } : null,
  )
}

/** Selects `positions` together, the first as the primary object. */
export function setObjectSelection(tr: Transaction, positions: number[]): Transaction {
  return setObjectUnits(
    tr,
    positions.map((pos) => ({ pos, box: null })),
  )
}

/**
 * `tr` with the objects of `state` selected again: an edit of a selected
 * object's node would otherwise let go of the ones selected with it.
 */
export function keepObjectSelection(tr: Transaction, state: EditorState): Transaction {
  const units = selectedObjectUnits(state)
  // one drawing pressed among its paragraph's stays selected through the edit as it is
  if (units.length === 0 || (units.length === 1 && units[0].box !== null)) return tr
  return setObjectUnits(tr, units)
}

/**
 * Shift+click on an object: adds it to the selection, or takes it out when it
 * is already there. False when the object stands alone and stays selected.
 */
export function toggleObjectUnit(view: EditorView, unit: ObjectUnit): boolean {
  const { state } = view
  if (!isUnit(state.doc, unit)) return false
  const current = selectedObjectUnits(state)
  // a group goes in or comes out whole
  const mates =
    unit.box === null
      ? groupMates(state.doc, [unit.pos])
          .filter((p) => p !== unit.pos)
          .map((pos): ObjectUnit => ({ pos, box: null }))
      : []
  const whole = [unit, ...mates]
  const has = (list: ObjectUnit[], u: ObjectUnit) => list.some((other) => sameUnit(other, u))
  const next = has(current, unit)
    ? current.filter((u) => !has(whole, u))
    : [...current, ...whole.filter((u) => !has(current, u))]
  if (next.length === 0) return false
  view.dispatch(setObjectUnits(state.tr, next))
  view.focus()
  return true
}

export function toggleObjectSelection(view: EditorView, pos: number): boolean {
  return toggleObjectUnit(view, { pos, box: null })
}

/** Keeps the objects selected with the primary one through the drag that is starting. */
export function holdObjectSelection(view: EditorView): void {
  const primary = primaryOf(view.state)
  const s = primary && ridingWith(view.state, primary)
  if (s && s.extras.length > 0) view.dispatch(view.state.tr.setMeta(key, { ...s, held: s.extras }))
}

/** The objects held since the drag began, where they are now; the hold ends. */
export function releaseHeldObjects(view: EditorView): ObjectUnit[] {
  const s = key.getState(view.state)
  if (!s || s.held.length === 0) return []
  view.dispatch(
    view.state.tr
      .setMeta(key, s.extras.length > 0 ? { ...s, held: [] } : null)
      .setMeta('addToHistory', false),
  )
  return s.held
}

/** the positions of every member of the groups `positions` belong to, in document order */
export function groupMates(doc: PmNode, positions: number[]): number[] {
  const ids = new Set<string>()
  for (const pos of positions) {
    const id = doc.nodeAt(pos)?.attrs.groupId as string | null | undefined
    if (id) ids.add(id)
  }
  if (ids.size === 0) return []
  const out: number[] = []
  doc.descendants((node, pos) => {
    if (ids.has(node.attrs.groupId as string) && isFloatingObject(node)) out.push(pos)
  })
  return out
}

/**
 * Copies of group members are not members of the group they were copied
 * from: several that arrive together form a group of their own, one alone is
 * an object of its own. Clipboard HTML does not carry the group, so objects
 * pasted from it arrive ungrouped anyway; this is for content that reaches
 * the document as nodes. (Not a transformPasted prop: having one is how the
 * paste lanes tell the document editor from a text box's.)
 */
function regroupPasted(trs: readonly Transaction[], state: EditorState): Transaction | null {
  const pasted = new Map<string, number[]>()
  trs.forEach((paste, index) => {
    if (!paste.docChanged || paste.getMeta('uiEvent') !== 'paste') return
    const later = trs.slice(index + 1)
    paste.mapping.maps.forEach((map, at) => {
      map.forEach((_from, _to, start, end) => {
        // where the pasted range is now, after the steps and transactions that followed
        const rest = paste.mapping.slice(at + 1)
        const through = (pos: number, side: number) =>
          later.reduce((p, t) => t.mapping.map(p, side), rest.map(pos, side))
        const from = through(start, -1)
        const to = Math.min(through(end, 1), state.doc.content.size)
        if (to <= from) return
        state.doc.nodesBetween(from, to, (node, pos) => {
          const id = node.attrs.groupId as string | null | undefined
          if (!id || pos < from) return
          const list = pasted.get(id) ?? []
          if (!list.includes(pos)) list.push(pos)
          pasted.set(id, list)
        })
      })
    })
  })
  if (pasted.size === 0) return null
  const tr = state.tr
  for (const positions of pasted.values()) {
    const groupId = positions.length > 1 ? newGroupId() : null
    for (const pos of positions) {
      const node = state.doc.nodeAt(pos)!
      tr.setNodeMarkup(pos, undefined, {
        ...node.attrs,
        groupId,
        groupBox: groupId ? node.attrs.groupBox : null,
      })
    }
  }
  return tr
}

/** A carried drawing whose paragraph is gone becomes a paragraph itself, standing where it stood. */
function strandedCarried(state: EditorState): Transaction | null {
  const tr = state.tr
  let anchored = false
  let onText = false
  state.doc.forEach((node, pos) => {
    const member = node.type.name === 'docProtected' && !!node.attrs.member
    const behindText = member && !!(node.attrs.member as GroupMemberSource).behindText
    const held = behindText ? onText : anchored
    onText = node.isTextblock || (onText && held && !!node.attrs.carried)
    if (node.attrs.carried && !held) {
      const down = Math.round(Number(node.attrs.carriedDy ?? 0) * 9525)
      tr.setNodeMarkup(pos, undefined, {
        ...node.attrs,
        carried: false,
        carriedDy: null,
        textboxes: (node.attrs.textboxes as TextboxDisplay[]).map((box) =>
          box.pageRelV || box.pagePinned
            ? box
            : { ...box, offsetYEmu: (box.offsetYEmu ?? 0) + down },
        ),
      })
    }
    anchored = member
  })
  if (!tr.docChanged) return null
  const sel = state.selection
  return sel instanceof NodeSelection ? tr.setSelection(NodeSelection.create(tr.doc, sel.from)) : tr
}

let carriedSettler: ((view: EditorView) => void) | null = null
export function setCarriedSettler(settler: ((view: EditorView) => void) | null): void {
  carriedSettler = settler
}

const carriedStops = new WeakMap<PmNode, Decoration[]>()

/**
 * A caret stop ahead of every carried drawing: the browser drops a selection
 * whose two ends both lie between non-editable blocks, so a drawing selected
 * between two others would lose it at the next key or pointer move.
 */
function carriedStopsOf(doc: PmNode): Decoration[] {
  let stops = carriedStops.get(doc)
  if (!stops) {
    stops = []
    doc.forEach((node, pos) => {
      if (!node.attrs.carried) return
      stops!.push(
        Decoration.widget(
          pos,
          () => {
            const stop = document.createElement('span')
            stop.className = 'doc-carried-stop'
            stop.appendChild(document.createElement('br'))
            return stop
          },
          // raw keeps it editable, which is what makes it a caret stop
          { side: -1, raw: true, key: 'carried-stop', ignoreSelection: true },
        ),
      )
    })
    carriedStops.set(doc, stops)
  }
  return stops
}

export const newGroupId = (): string =>
  `g${Date.now().toString(36)}${Math.random().toString(36).slice(2, 8)}`

/** The selected objects as clipboard content: each a block of its own, in document order. */
function objectsSlice(state: EditorState, positions: number[]): Slice {
  const paragraph = state.schema.nodes.docParagraph
  const blocks = [...positions]
    .sort((a, b) => a - b)
    .flatMap((pos) => {
      const node = state.doc.nodeAt(pos)
      if (!node) return []
      return [node.isInline ? paragraph.create(null, node) : node]
    })
  return new Slice(Fragment.fromArray(blocks), 0, 0)
}

/**
 * Copy and Cut take every selected object: the node selection alone would put
 * only the primary one on the clipboard and cut only that one out of a group.
 */
function copyObjects(view: EditorView, event: ClipboardEvent, cut: boolean): boolean {
  // text being edited inside one of the objects is what the user is copying, not the objects
  const nested = (event.target as Element | null)?.closest?.(NESTED_EDITORS)
  // a selected shape's text holds the caret ready for typing: until it is in text mode the shape is meant
  const waiting =
    !!nested?.matches('.doc-textbox-editor') && !nested.closest('.doc-content-editing')
  if (nested && nested !== view.dom && !waiting) return false
  const units = selectedObjectUnits(view.state)
  if (units.length < 2 || !event.clipboardData) return false
  const positions = wholeNodesOf(view.state.doc, units)
  // one drawing cannot leave its paragraph without the others: nothing is copied or cut
  if (!positions) {
    event.preventDefault()
    return true
  }
  const slice = objectsSlice(view.state, positions)
  const { dom } = view.serializeForClipboard(slice)
  event.preventDefault()
  event.clipboardData.clearData()
  event.clipboardData.setData('text/html', dom.innerHTML)
  event.clipboardData.setData('text/plain', slice.content.textBetween(0, slice.content.size, '\n'))
  if (cut && view.editable) deleteObjects(view, positions)
  return true
}

/**
 * The nodes the units cover; null when a paragraph's drawings are only partly
 * among them. The file writer takes a paragraph's drawings as they were read,
 * so one of them cannot be removed alone.
 */
function wholeNodesOf(doc: PmNode, units: ObjectUnit[]): number[] | null {
  const out = new Set<number>()
  for (const unit of units) {
    if (unit.box !== null) {
      const boxes = doc.nodeAt(unit.pos)?.attrs.textboxes as TextboxDisplay[] | null
      const all = boxes?.every((_, i) => units.some((u) => u.pos === unit.pos && u.box === i))
      if (!all) return null
    }
    out.add(unit.pos)
  }
  return [...out]
}

function deleteObjects(view: EditorView, positions: number[]): void {
  const tr = view.state.tr
  for (const pos of [...positions].sort((a, b) => b - a)) {
    const node = tr.doc.nodeAt(pos)
    if (node) tr.delete(pos, pos + node.nodeSize)
  }
  view.dispatch(tr.setMeta(key, null).scrollIntoView())
}

/**
 * @param objectAt the floating object a press landed on (the hit test knows
 *   about behind-text objects the DOM target never reaches)
 */
export function objectMultiSelectPlugin(
  objectAt: (view: EditorView, event: MouseEvent) => ObjectUnit | null,
): Plugin<ObjectSelectState | null> {
  return new Plugin<ObjectSelectState | null>({
    key,
    state: {
      init: () => null,
      apply(tr, prev, _old, state) {
        const meta = tr.getMeta(key) as ObjectSelectState | null | undefined
        if (meta !== undefined) return meta
        if (!prev) return null
        const follow = (units: ObjectUnit[]) =>
          units
            .map((unit) => ({ pos: tr.mapping.map(unit.pos), box: unit.box }))
            .filter((unit) => isUnit(state.doc, unit))
        const primary = tr.mapping.map(prev.primary)
        const held = follow(prev.held)
        // picking another drawing of the primary one's paragraph moves on too, on the same node
        const moved =
          primaryPosOf(state) !== primary ||
          (prev.primaryBox !== null && selectedBoxIndex(state) !== prev.primaryBox)
        // only a hold outlives the selection, until the drag lets go
        if (moved)
          return held.length > 0
            ? { primary: primaryPosOf(state) ?? -1, primaryBox: null, extras: [], held }
            : null
        const extras = follow(prev.extras).filter(
          (unit) => !(unit.pos === primary && unit.box === prev.primaryBox),
        )
        return extras.length > 0 || held.length > 0 ? { ...prev, primary, extras, held } : null
      },
    },
    appendTransaction(trs, _old, state) {
      const pasted = regroupPasted(trs, state)
      if (pasted) return pasted
      const stranded = trs.some((tr) => tr.docChanged) ? strandedCarried(state) : null
      if (stranded) return stranded
      // a group selects whole: picking one member brings the others along
      const units = selectedObjectUnits(state)
      const selected = units.flatMap((unit) => (unit.box === null ? [unit.pos] : []))
      if (selected.length === 0) return null
      const missing = groupMates(state.doc, selected).filter((pos) => !selected.includes(pos))
      if (missing.length === 0) return null
      const held = key.getState(state)?.held ?? []
      const tr = setObjectUnits(state.tr, [
        ...units,
        ...missing.map((pos): ObjectUnit => ({ pos, box: null })),
      ])
      return held.length > 0
        ? tr.setMeta(key, { ...(tr.getMeta(key) as ObjectSelectState), held })
        : tr
    },
    props: {
      decorations(state) {
        const stops = carriedStopsOf(state.doc)
        const s = key.getState(state)
        if (!s && stops.length === 0) return null
        // one drawing of a shared paragraph is framed on its own box, not on the node
        const extras = selectedObjectUnits(state)
          .slice(1)
          .flatMap(({ pos, box }) => {
            const node = box === null ? state.doc.nodeAt(pos) : null
            return node
              ? [Decoration.node(pos, pos + node.nodeSize, { class: 'doc-multi-selected' })]
              : []
          })
        return DecorationSet.create(state.doc, [...stops, ...extras])
      },
      // Delete takes every selected object, not only the primary one
      handleKeyDown(view, event) {
        if (event.key !== 'Backspace' && event.key !== 'Delete') return false
        const units = selectedObjectUnits(view.state)
        if (units.length < 2 || !view.editable) return false
        const positions = wholeNodesOf(view.state.doc, units)
        if (positions) deleteObjects(view, positions)
        return true
      },
    },
    view(view) {
      // capture phase: ahead of the drag handlers and of the modifier-click
      // that adds a text range
      const onDown = (event: MouseEvent) => {
        // the secondary button opens the menu for the objects selected: it never adds one
        const menu = event.button === 2 || (event.ctrlKey && isMac())
        if ((event.button !== 0 && !menu) || !view.editable) return
        // a grip of the selected object resizes or turns it, whatever keys are held
        if ((event.target as Element | null)?.closest?.(OBJECT_GRIPS)) return
        const selected = selectedObjectUnits(view.state)
        if (selected.length === 0) return
        const adding = !menu && (event.shiftKey || event.metaKey || event.ctrlKey)
        if (!adding && selected.length < 2) return
        const hit = objectAt(view, event)
        const unit = hit && objectUnitAt(view.state.doc, hit.pos, hit.box)
        if (!unit) return
        if (adding) {
          event.preventDefault()
          event.stopPropagation()
          toggleObjectUnit(view, unit)
        } else if (selected.some((u) => sameUnit(u, unit))) {
          // a press on one of the selected objects grabs them all: it becomes
          // the primary one and the press goes on to the drag handlers
          if (!sameUnit(unit, selected[0]))
            view.dispatch(
              setObjectUnits(view.state.tr, [unit, ...selected.filter((u) => !sameUnit(u, unit))]),
            )
        } else if (unit.pos === selected[0].pos) {
          // another drawing of the primary one's paragraph: the node selection
          // does not move, so the selection has to be told it is over
          view.dispatch(view.state.tr.setMeta(key, null).setMeta('addToHistory', false))
        }
      }
      // ahead of the handlers that copy the primary object alone
      const onClipboard = (event: ClipboardEvent) => {
        if (copyObjects(view, event, event.type === 'cut')) event.stopImmediatePropagation()
      }
      view.dom.addEventListener('mousedown', onDown, true)
      view.dom.addEventListener('copy', onClipboard, true)
      view.dom.addEventListener('cut', onClipboard, true)
      let framed: HTMLElement[] = []
      return {
        update: (current, prev) => {
          framed = frameSelectedDrawings(current, framed)
          if (current.state.doc === prev.doc || carriedStopsOf(current.state.doc).length === 0)
            return
          // a dispatch from inside the update would re-enter the view
          void Promise.resolve().then(() => {
            if (!current.isDestroyed) carriedSettler?.(current)
          })
        },
        destroy: () => {
          for (const el of framed) el.classList.remove(BOX_SELECTED)
          view.dom.removeEventListener('mousedown', onDown, true)
          view.dom.removeEventListener('copy', onClipboard, true)
          view.dom.removeEventListener('cut', onClipboard, true)
        },
      }
    },
  })
}

const BOX_SELECTED = 'doc-box-selected'

/** the element that shows one drawing of the node at `pos` */
export function drawingElement(view: EditorView, unit: ObjectUnit): HTMLElement | null {
  if (unit.box === null) return null
  const dom = view.nodeDOM(unit.pos)
  if (!(dom instanceof HTMLElement)) return null
  return dom.querySelectorAll<HTMLElement>('.doc-textbox')[unit.box] ?? null
}

let drawingLookups = 0
/** how many drawings the selection frames have looked up on the page so far */
export const frameLookupCount = (): number => drawingLookups

/**
 * The frames on the drawings of shared paragraphs that are selected with
 * other objects. The node view redraws its boxes on its own, so the class is
 * put back after every update: one lookup per such drawing, none while there
 * is none.
 */
function frameSelectedDrawings(view: EditorView, framed: HTMLElement[]): HTMLElement[] {
  const units = key.getState(view.state) ? selectedObjectUnits(view.state) : []
  const drawings = units.length > 1 ? units.filter((unit) => unit.box !== null) : []
  if (drawings.length === 0 && framed.length === 0) return framed
  const next = drawings.flatMap((unit) => {
    drawingLookups++
    const el = drawingElement(view, unit)
    return el ? [el] : []
  })
  for (const el of framed) if (!next.includes(el)) el.classList.remove(BOX_SELECTED)
  for (const el of next) el.classList.add(BOX_SELECTED)
  return next
}

/** the editors of text inside an object: a text box's, a table cell's */
const NESTED_EDITORS = '.doc-textbox-editor, [contenteditable="true"]'

const OBJECT_GRIPS =
  '.img-resize-handle, .box-resize-handle, .box-rotate-handle, .doc-pic-rotate-handle'

const isMac = (): boolean => typeof navigator !== 'undefined' && /Mac/.test(navigator.platform)
