import { Gapcursor } from '@tiptap/extensions'
import { GapCursor, gapCursor } from '@tiptap/pm/gapcursor'
import type { Node as ProseMirrorNode } from '@tiptap/pm/model'
import type { EditorState } from '@tiptap/pm/state'
import { Decoration, DecorationSet } from '@tiptap/pm/view'

function drawGapCursor(): HTMLElement {
  const node = document.createElement('div')
  node.className = 'ProseMirror-gapcursor'
  return node
}

/**
 * The stock gap cursor builds a new element in every state, and ProseMirror
 * never keeps a widget whose element is already in the page: each update of
 * the view, a hovered table border included, replaced the caret, and every
 * block after it was restyled. The same decoration stays while it applies.
 */
export const StableGapcursor = Gapcursor.extend({
  addProseMirrorPlugins() {
    const plugin = gapCursor()
    let shown: { doc: ProseMirrorNode; head: number; set: DecorationSet } | null = null
    ;(plugin.props as { decorations: (state: EditorState) => DecorationSet | null }).decorations = (
      state,
    ) => {
      if (!(state.selection instanceof GapCursor)) return null
      const { head } = state.selection
      if (shown?.doc !== state.doc || shown.head !== head) {
        const caret = Decoration.widget(head, drawGapCursor, { key: 'gapcursor' })
        shown = { doc: state.doc, head, set: DecorationSet.create(state.doc, [caret]) }
      }
      return shown.set
    }
    return [plugin]
  },
})
