import { Extension } from '@tiptap/core'
import { moveSelectedBlocks, uiOp } from './ops'

export interface BlockKeymapOptions {
  /** ask for the address of a link on the selection */
  onLink: () => void
}

/**
 * SecondBrain-parity block shortcuts: ⌘D duplicate, ⌘⇧⌫ delete,
 * ⌘⇧↑/↓ move the current top-level block, ⌘K link.
 */
export const BlockKeymap = Extension.create<BlockKeymapOptions>({
  name: 'blockKeymap',

  addOptions() {
    return { onLink: () => {} }
  },

  addKeyboardShortcuts() {
    return {
      'Mod-d': () => uiOp(this.editor, { op: 'duplicateBlocks', target: 'selection' }),
      'Mod-D': () => uiOp(this.editor, { op: 'duplicateBlocks', target: 'selection' }),
      'Mod-Shift-Backspace': () => uiOp(this.editor, { op: 'deleteBlocks', target: 'selection' }),
      'Mod-Shift-ArrowUp': () => moveSelectedBlocks(this.editor, -1),
      'Mod-Shift-ArrowDown': () => moveSelectedBlocks(this.editor, 1),
      'Mod-k': () => {
        const editor = this.editor
        if (editor.isActive('link')) {
          return uiOp(editor, { op: 'setLink', target: 'selection', href: null })
        }
        this.options.onLink()
        return true
      },
    }
  },
})
