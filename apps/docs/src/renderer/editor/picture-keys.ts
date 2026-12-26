/**
 * Keys pressed while a picture is selected. They are taken before the editor's
 * keymaps, which act on the selection as if it were text.
 */
import { NodeSelection, Plugin, type EditorState } from '@tiptap/pm/state'
import type { Node as PmNode } from '@tiptap/pm/model'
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

/**
 * Tab does nothing on a selected picture: typed as a character it would take the picture's place.
 * The arrow keys move a floating one; in a line of text they leave it, as from any character.
 */
export function pictureKeysPlugin(): Plugin {
  const nudged = pictureNudger()
  return new Plugin({
    props: {
      handleDOMEvents: {
        keydown: (view, event) => {
          const picture = view.editable && selectedPicture(view.state)
          if (!picture) return false
          if (event.key !== 'Tab' && !nudged(view, picture.pos, event)) return false
          event.preventDefault()
          return true
        },
      },
    },
  })
}
