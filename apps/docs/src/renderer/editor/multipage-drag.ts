import type { Node as PMNode } from '@tiptap/pm/model'
import { TextSelection, type Selection } from '@tiptap/pm/state'
import { dragAutoscroll } from './drag-autoscroll'

export interface DragBlock {
  from: number
  to: number
}

export interface MultipageDrag {
  x: number
  y: number
  /** began on a painted page: not the browser's to extend, it keeps its own anchor */
  picked: boolean
  anchor: number | null
  /** the paragraph a triple click selected: the drag takes whole paragraphs from it */
  block: DragBlock | null
  end(): void
}

/** The paragraph a triple click has just selected whole, an empty one too. */
export function pressedParagraph(sel: Selection): DragBlock | null {
  const { $from, $to } = sel
  const whole =
    sel instanceof TextSelection &&
    $from.parent.inlineContent &&
    $from.sameParent($to) &&
    $from.parentOffset === 0 &&
    $to.parentOffset === $to.parent.content.size
  return whole ? { from: sel.from, to: sel.to } : null
}

/** A paragraph drag carried to `pos`: the paragraph it began on, the one at `pos` and all between. */
export function paragraphDragSelection(doc: PMNode, block: DragBlock, pos: number): TextSelection {
  const $pos = doc.resolve(pos)
  const $in = $pos.parent.inlineContent ? $pos : TextSelection.between($pos, $pos).$head
  const at = { from: $in.start(), to: $in.end() }
  return at.from < block.from
    ? TextSelection.create(doc, block.to, at.from)
    : TextSelection.create(doc, block.from, at.to)
}

export interface MultipageDragHost {
  pane: HTMLElement
  pageAt(x: number, y: number): number | null
  /** the page the editor is rendered on, which trails `setActivePage` until the next render */
  activePage(): number | null
  setActivePage(page: number): void
  /** false while the press has left the selection as it was: on selected text it may yet drag the text away */
  selecting(): boolean
  extend(): void
  onEnd(): void
}

/**
 * A text drag in Multiple Pages. Only the active page is the editor, so while
 * the drag is held the active page is the one under the pointer and the text
 * there stays selectable.
 */
export function startMultipageDrag(
  host: MultipageDragHost,
  x: number,
  y: number,
  picked: boolean,
  block: DragBlock | null = null,
): MultipageDrag {
  const { pane } = host
  let ended = false
  const update = () => {
    // a press on a painted page has no anchor until that page is the editor
    if (ended || (picked ? drag.anchor == null : !block && !host.selecting())) return
    const page = host.pageAt(drag.x, drag.y)
    if (page == null) return
    // restated on every move: a turn asked for by an earlier move may not have rendered yet
    host.setActivePage(page)
    if (picked && page === host.activePage()) host.extend()
  }
  // a drag the browser extends brings its own autoscroll
  const scroll = picked ? dragAutoscroll(pane, update) : null
  const onMove = (e: MouseEvent) => {
    if (!(e.buttons & 1)) return end()
    drag.x = e.clientX
    drag.y = scroll ? scroll.track(e.clientY) : e.clientY
    update()
  }
  const end = () => {
    if (ended) return
    ended = true
    scroll?.stop()
    window.removeEventListener('mousemove', onMove, true)
    window.removeEventListener('mouseup', end, true)
    window.removeEventListener('dragstart', end, true)
    window.removeEventListener('blur', end)
    pane.removeEventListener('scroll', update)
    host.onEnd()
  }
  const drag: MultipageDrag = { x, y, picked, anchor: null, block, end }
  window.addEventListener('mousemove', onMove, true)
  window.addEventListener('mouseup', end, true)
  // the press turned into a drag-and-drop of the selection, which sends no mouseup
  window.addEventListener('dragstart', end, true)
  window.addEventListener('blur', end)
  pane.addEventListener('scroll', update)
  return drag
}
