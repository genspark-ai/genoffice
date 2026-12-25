import { Extension } from '@tiptap/core'
import { Plugin } from '@tiptap/pm/state'
import type { EditorView } from '@tiptap/pm/view'

/** the browser reports a click's selection a moment after the click: a command or a key sent in between reads it here */
export function readPendingSelection(view: EditorView): void {
  ;(view as unknown as { domObserver?: { flush(): void } }).domObserver?.flush()
}

/**
 * A key acts where the last click was. While the page is busy, for example with
 * saving a long document, the click and the key both wait, and the key goes
 * before the browser's report: Enter would split the paragraph that had the
 * caret before the click.
 */
export const PendingSelection = Extension.create({
  name: 'pendingSelection',
  // before every keydown handler that acts on the selection
  priority: 10_000,

  addProseMirrorPlugins() {
    return [
      new Plugin({
        props: {
          handleDOMEvents: {
            keydown: (view, event) => {
              if (!event.isComposing) readPendingSelection(view)
              return false
            },
          },
        },
      }),
    ]
  },
})
