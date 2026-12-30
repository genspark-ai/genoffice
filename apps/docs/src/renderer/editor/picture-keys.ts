/**
 * Keys pressed while a picture is selected. They are taken before the editor's
 * keymaps, which act on the selection as if it were text.
 */
import { NodeSelection, Plugin, Selection, TextSelection, type EditorState } from '@tiptap/pm/state'
import type { Node as PmNode } from '@tiptap/pm/model'
import type { EditorView } from '@tiptap/pm/view'
import { pictureNudger } from './picture-nudge'

/** the picture that is the selection, in line with the text or floating */
export function selectedPicture(state: EditorState): { pos: number; node: PmNode } | null {
  const { selection } = state
  if (!(selection instanceof NodeSelection)) return null
  const { node, from } = selection
  const picture =
    node.type.name === 'docInlineImage' ||
    (node.type.name === 'docProtected' && node.attrs.blockType === 'image')
  return picture ? { pos: from, node } : null
}

const isRunPicture = (node: PmNode | null | undefined): node is PmNode =>
  node?.type.name === 'docInlineImage' && !node.attrs.rule

const isFloatingBlock = (node: PmNode | null | undefined): boolean =>
  node?.type.name === 'docProtected' && node.attrs.blockType === 'image' && !!node.attrs.imageWrap

/**
 * Left / Right with a caret beside a picture, as in Word: one press takes the
 * caret to the other side of a picture in the line, and a floating picture is
 * not a stop on the way to the next paragraph.
 */
function stepOverPicture(view: EditorView, key: string): boolean {
  const { selection, doc } = view.state
  if (!(selection instanceof TextSelection) || !selection.empty) return false
  const $pos = selection.$head
  const dom = view.domAtPos($pos.pos).node
  const el = dom instanceof Element ? dom : dom.parentElement
  const rtl = !!el && getComputedStyle(el).direction === 'rtl'
  const forward = (key === 'ArrowRight') !== rtl
  let target: Selection | null = null
  const beside = forward ? $pos.nodeAfter : $pos.nodeBefore
  if (isRunPicture(beside)) {
    target = TextSelection.create(doc, $pos.pos + (forward ? beside.nodeSize : -beside.nodeSize))
  } else if ($pos.depth > 0 && (forward ? !$pos.nodeAfter : !$pos.nodeBefore)) {
    const $edge = doc.resolve(forward ? $pos.after() : $pos.before())
    if (!isFloatingBlock(forward ? $edge.nodeAfter : $edge.nodeBefore)) return false
    let at = $edge.pos
    for (;;) {
      const $at = doc.resolve(at)
      const next = forward ? $at.nodeAfter : $at.nodeBefore
      if (!isFloatingBlock(next)) break
      at += forward ? next!.nodeSize : -next!.nodeSize
    }
    const $at = doc.resolve(at)
    if (!(forward ? $at.nodeAfter : $at.nodeBefore)?.isTextblock) return false
    target = TextSelection.create(doc, at + (forward ? 1 : -1))
  }
  if (!target) return false
  view.dispatch(view.state.tr.setSelection(target).scrollIntoView())
  return true
}

/**
 * Tab does nothing on a selected picture: typed as a character it would take the picture's place.
 * The arrow keys move a floating one; in a line of text they leave it, as from any character.
 * Enter takes the place of a selected picture in the line, as it does of selected text.
 */
export function pictureKeysPlugin(): Plugin {
  const nudged = pictureNudger()
  return new Plugin({
    props: {
      handleDOMEvents: {
        keydown: (view, event) => {
          if (!view.editable) return false
          const plain = !event.shiftKey && !event.metaKey && !event.ctrlKey && !event.altKey
          if (plain && (event.key === 'ArrowLeft' || event.key === 'ArrowRight')) {
            if (stepOverPicture(view, event.key)) {
              event.preventDefault()
              return true
            }
          }
          const picture = selectedPicture(view.state)
          if (!picture) return false
          if (
            plain &&
            event.key === 'Enter' &&
            !event.isComposing &&
            isRunPicture(picture.node) &&
            !picture.node.attrs.wrap
          ) {
            // the caret left behind takes the Enter like any other
            view.dispatch(view.state.tr.deleteSelection())
            return false
          }
          if (event.key !== 'Tab' && !nudged(view, picture.pos, event)) return false
          event.preventDefault()
          return true
        },
      },
    },
  })
}
