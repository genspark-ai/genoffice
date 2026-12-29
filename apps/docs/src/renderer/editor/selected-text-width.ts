import type { Editor } from '@tiptap/core'
import { textStretch } from './asian-layout'
import { pageZoom } from './object-align'

/** how wide the selected text is on the page, in twips: its lines end to end */
export function selectedTextWidth(editor: Editor): number {
  const stretch = textStretch(editor.state)
  if (!stretch) return 0
  const start = editor.view.domAtPos(stretch.from, 1)
  const end = editor.view.domAtPos(stretch.to, -1)
  const whole = document.createRange()
  whole.setStart(start.node, start.offset)
  whole.setEnd(end.node, end.offset)
  const walker = document.createTreeWalker(whole.commonAncestorContainer, NodeFilter.SHOW_TEXT)
  let px = 0
  for (let node: Node | null = walker.currentNode; node; node = walker.nextNode()) {
    if (node.nodeType !== Node.TEXT_NODE || !whole.intersectsNode(node)) continue
    // text nodes only: an element's own boxes would count its text twice
    const part = document.createRange()
    part.setStart(node, node === whole.startContainer ? whole.startOffset : 0)
    part.setEnd(node, node === whole.endContainer ? whole.endOffset : (node as Text).length)
    // vertical text runs down the page: its length is the height of its boxes
    const down = getComputedStyle(node.parentElement!).writingMode.startsWith('vertical')
    for (const box of part.getClientRects()) px += down ? box.height : box.width
  }
  return Math.round((px / pageZoom()) * 15)
}
