import { Selection, TextSelection, type EditorState } from '@tiptap/pm/state'
import type { EditorView } from '@tiptap/pm/view'
import type { EditingViewport } from './viewport-editing'

type Arrow = 'left' | 'right' | 'up' | 'down'

export function arrowDirection(event: KeyboardEvent): Arrow | undefined {
  if (event.ctrlKey || event.metaKey || event.altKey) return
  switch (event.key) {
    case 'ArrowLeft':
      return 'left'
    case 'ArrowRight':
      return 'right'
    case 'ArrowUp':
      return 'up'
    case 'ArrowDown':
      return 'down'
  }
}

export function logicalDirection(
  view: EditorView,
  arrow: Arrow | 'forward' | 'backward',
  selection = view.state.selection,
) {
  if (arrow === 'forward' || arrow === 'backward') return arrow === 'forward' ? 1 : -1
  if (arrow === 'up' || arrow === 'down') return arrow === 'down' ? 1 : -1
  const { $head } = selection
  const textblock = $head.depth && view.nodeDOM($head.before())
  const rtl =
    getComputedStyle(textblock instanceof Element ? textblock : view.dom).direction === 'rtl'
  return (arrow === 'right') !== rtl ? 1 : -1
}

const graphemes = new Intl.Segmenter(undefined, { granularity: 'grapheme' })

/** Hit-test one rendered line by its caret rectangles. Unlike posAtCoords this
 * works while the input host is clipped or outside the physical viewport. */
export function caretOnLine(view: EditorView, x: number) {
  const { $head } = view.state.selection
  const line = view.coordsAtPos($head.pos)
  let best = $head.pos
  let distance = Math.abs(line.left - x)
  const segments = new Map<string, Intl.Segments>()
  for (const dir of [-1, 1]) {
    let pos = $head.pos
    while (distance > 0 && (dir < 0 ? pos > $head.start() : pos < $head.end())) {
      const at = view.state.doc.resolve(pos)
      const index = at.index() - (dir < 0 && !at.textOffset ? 1 : 0)
      const child = at.parent.child(index)
      if (child.text) {
        let run = segments.get(child.text)
        if (!run) segments.set(child.text, (run = graphemes.segment(child.text)))
        const offset = at.textOffset || (dir < 0 ? child.text.length : 0)
        const cluster = run.containing(dir < 0 ? offset - 1 : offset)!
        pos += cluster.index + (dir < 0 ? 0 : cluster.segment.length) - offset
      } else pos += dir * child.nodeSize
      const rect = view.coordsAtPos(pos, -dir)
      if (rect.bottom <= line.top || rect.top >= line.bottom) break
      const delta = Math.abs(rect.left - x)
      if (delta < distance) {
        best = pos
        distance = delta
      }
    }
  }
  return best
}

/** Resolve a visual Shift+arrow movement while the editing host owns the caret.
 * The caller commits the source selection before a deferred selectionchange. */
export function extendViewportArrow(
  view: EditorView,
  editing: EditingViewport,
  source: EditorState,
  arrow: Arrow,
) {
  const native = view.dom.ownerDocument.getSelection()
  const local = editing.toLocal(source.selection.head)
  if (local === undefined || !view.hasFocus() || !native?.modify) return
  const { anchorNode, anchorOffset, focusNode, focusOffset } = native
  if (!anchorNode || !focusNode) return
  const { node, offset } = view.domAtPos(local)
  try {
    native.collapse(node, offset)
    const vertical = arrow === 'up' || arrow === 'down'
    native.modify(
      'extend',
      arrow === 'up' ? 'backward' : arrow === 'down' ? 'forward' : arrow,
      vertical ? 'line' : 'character',
    )
    if (!native.focusNode || !view.dom.contains(native.focusNode)) return
    const head = editing.toSource(view.posAtDOM(native.focusNode, native.focusOffset))
    if (head !== undefined && head !== source.selection.head)
      return TextSelection.between(source.selection.$anchor, source.doc.resolve(head))
  } finally {
    native.setBaseAndExtent(anchorNode, anchorOffset, focusNode, focusOffset)
  }
}

/** A native view can move within its window. Only bridge an outer edge where
 * its next caret belongs to the authoritative document outside that window. */
export function arrowAcrossWindow(
  view: EditorView,
  editing: EditingViewport,
  source: EditorState,
  arrow: Arrow,
  extend: boolean,
) {
  const selection = source.selection
  const local = view.state.selection
  if (!(selection instanceof TextSelection) || !(local instanceof TextSelection)) return
  const { $head } = local
  if (!$head.parent.inlineContent || editing.toSource($head.pos) !== selection.head) return
  const vertical = arrow === 'up' || arrow === 'down'
  if (!vertical && $head.pos !== $head.start() && $head.pos !== $head.end()) return
  const dir = logicalDirection(view, arrow)
  if (!extend && !selection.empty && !vertical) return
  const forward = dir > 0
  if (!vertical && $head.pos !== (forward ? $head.end() : $head.start())) return
  const outside = forward ? $head.after() : $head.before()
  if (Selection.findFrom(view.state.doc.resolve(outside), dir, extend)) return
  const boundary = editing.toSource(forward ? $head.end() : $head.start())
  if (boundary === undefined) return
  const edge = source.doc.resolve(boundary)
  const sourceEdge = forward ? edge.end() : edge.start()
  if (
    sourceEdge === boundary &&
    (forward ? edge.after() === source.doc.content.size : !edge.before())
  )
    return
  // Vertical endOfTextblock uses the selection extremum. Arrow extension
  // moves the head even when the selection points backward.
  const caretState =
    vertical && !local.empty
      ? view.state.apply(
          view.state.tr.setSelection(TextSelection.create(view.state.doc, local.head)),
        )
      : view.state
  if (!view.endOfTextblock(arrow, caretState)) return
  let next: Selection | null
  if (sourceEdge !== boundary) {
    // A bounded paragraph may end inside the source text. Move one user-
    // perceived character, including surrogate pairs and combining marks.
    const neighbor = forward ? edge.nodeAfter : edge.nodeBefore
    const text = neighbor?.text
    const cluster = text && graphemes.segment(text).containing(forward ? 0 : text.length - 1)
    next = Selection.near(
      source.doc.resolve(boundary + dir * (cluster ? cluster.segment.length : 1)),
      dir,
    )
  } else {
    next = Selection.findFrom(
      source.doc.resolve(forward ? edge.after() : edge.before()),
      dir,
      extend,
    )
  }
  if (!next) return
  return {
    selection: extend ? TextSelection.between(selection.$anchor, next.$head, dir) : next,
    caretX: vertical ? view.coordsAtPos(local.head).left : undefined,
  }
}
