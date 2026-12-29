import { charsIn, editSelection, placeSelection } from './active-edit'
import type { TextPos } from './action-context'

type Direction = 'backward' | 'forward'

/**
 * A text opened for editing holds each word in a box as wide as the layout engine made it.
 * Up and down do not see into such boxes: up only reaches the last word of a line, down only
 * the first. While `move` runs the words are inline, as far apart as in their boxes.
 */
function withWordsInline(root: HTMLElement, move: () => void): void {
  const boxes = (of: HTMLElement): HTMLElement[] =>
    [...of.querySelectorAll<HTMLElement>('[data-layout-fragment]')].filter(
      (f) => f.style.display === 'inline-block',
    )
  const words = boxes(root)
  if (!words.length) return move()

  // measured on a copy outside the stage, which is scaled and may be turned
  const copy = root.cloneNode(true) as HTMLElement
  copy.contentEditable = 'false'
  copy.style.cssText += ';position:fixed;left:-99999px;top:0;visibility:hidden'
  const copies = boxes(copy)
  for (const c of copies) c.style.width = ''
  document.body.append(copy)
  const own = copies.map((c) => c.getBoundingClientRect().width)
  copy.remove()

  const margins = words.map((w) => w.style.marginRight)
  words.forEach((w, i) => {
    w.style.marginRight = `${(parseFloat(w.style.width) || own[i]!) - own[i]!}px`
    // the width stays, unused: read back and set again it would be rounded
    w.style.display = 'inline'
  })
  try {
    move()
  } finally {
    words.forEach((w, i) => {
      w.style.display = 'inline-block'
      w.style.marginRight = margins[i]!
    })
  }
}

/** The very start or the very end of the text */
function atEdge(root: HTMLElement, { para, at }: TextPos, direction: Direction): boolean {
  if (direction === 'backward') return para === 0 && at === 0
  const last = root.children[root.children.length - 1]
  if (!last || para < root.children.length - 1) return false
  const all = document.createRange()
  all.selectNodeContents(last)
  return at >= charsIn(all)
}

/**
 * The up and down keys in a text open for editing, by the line or by the paragraph. The caret
 * goes to the nearest place to its own column, which it keeps over shorter lines. By the line,
 * it stays where it is from the first line up and from the last line down.
 */
export function moveByLine(
  root: HTMLElement,
  direction: Direction,
  extend: boolean,
  by: 'line' | 'paragraph' = 'line',
): void {
  const sel = window.getSelection()
  if (!sel?.focusNode || !root.contains(sel.focusNode)) return
  // from the end that moves, and only then: setting the caret forgets its column
  if (!extend && !sel.isCollapsed) sel.collapse(sel.focusNode, sel.focusOffset)
  const from = editSelection()
  withWordsInline(root, () => {
    sel.modify(extend ? 'extend' : 'move', direction, by)
    const to = editSelection()
    if (by === 'paragraph' || !from || !to) return
    // From the first and the last line the browser goes on to the very start and end. Another
    // paragraph was another line; in the same one, the line the caret was on tells.
    if (to.focus.para !== from.focus.para || !atEdge(root, to.focus, direction)) return
    placeSelection(root, { anchor: from.focus, focus: from.focus })
    sel.modify('move', direction, 'lineboundary')
    const line = editSelection()
    placeSelection(root, line && atEdge(root, line.focus, direction) ? from : to)
  })
  const at = sel.focusNode instanceof Element ? sel.focusNode : sel.focusNode?.parentElement
  at?.scrollIntoView?.({ block: 'nearest', inline: 'nearest' })
}
