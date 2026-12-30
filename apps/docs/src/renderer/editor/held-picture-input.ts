/**
 * A bitmap pasted or an image file dropped into a header, footer or text box
 * goes into its text at the caret, as it does in the document's own.
 */
import type { Editor } from '@tiptap/core'
import { Plugin, TextSelection } from '@tiptap/pm/state'
import { selectPictureBeforeCaret } from './insert-picture'
import { imageFileMime, imageFileUrl } from './picture-decode'

const imageFiles = (data: DataTransfer | null): File[] =>
  [...(data?.files ?? [])].filter((file) => imageFileMime(file))

async function insertFiles(editor: Editor, files: File[], select: boolean): Promise<void> {
  // the ribbon module imports the editor's extensions: loaded when first needed
  const { insertImageFromDataUrl } = await import('../components/ribbon-tabs')
  let inserted = false
  for (const file of files) {
    const url = await imageFileUrl(file)
    if (url && (await insertImageFromDataUrl(editor, url))) inserted = true
  }
  if (inserted && select) selectPictureBeforeCaret(editor)
  // a text box hands its text to the document, so the pictures are in the undo history at once
  if (inserted && !editor.schema.nodes.hfField)
    window.dispatchEvent(new Event('ai-docs-commit-tables'))
}

export function heldPictureInputPlugin(editor: Editor): Plugin {
  // the document's editor has its own paste and drop lanes
  const held = !editor.schema.nodes.docProtected
  return new Plugin({
    props: {
      handlePaste: (view, event) => {
        if (!held || !view.editable) return false
        const data = event.clipboardData
        const files = imageFiles(data)
        // text beside the bitmap, or our own copied picture, pastes as markup
        if (files.length === 0 || data?.getData('text/plain').trim()) return false
        if (data?.getData('text/html').includes('data-inline-image')) return false
        void insertFiles(editor, files.slice(0, 1), false)
        return true
      },
      handleDrop: (view, event) => {
        if (!held || !view.editable) return false
        const files = imageFiles(event.dataTransfer)
        if (files.length === 0) return false
        const hit = view.posAtCoords({ left: event.clientX, top: event.clientY })
        if (!hit) return false
        event.preventDefault()
        const at = TextSelection.near(view.state.doc.resolve(hit.pos))
        view.dispatch(view.state.tr.setSelection(at))
        void insertFiles(editor, files, true)
        return true
      },
    },
  })
}
