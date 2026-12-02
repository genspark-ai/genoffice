import type { Editor } from '@tiptap/core'

/**
 * Tracks which textbox sub-editor (if any) should receive ribbon commands.
 * The last-focused sub-editor stays active until the main editor takes focus
 * back, so clicking a ribbon button (which briefly steals focus) still routes
 * the command into the textbox — mirroring how Word keeps the shape selected.
 */

type Listener = (docChanged: boolean) => void

let active: Editor | null = null
const listeners = new Set<Listener>()

function emit(docChanged: boolean): void {
  for (const fn of listeners) fn(docChanged)
}

/** the sub-editor ribbon commands should target, or null for the main editor */
export function getActiveSubEditor(): Editor | null {
  if (active?.isDestroyed) active = null
  return active
}

/** pass null when the main editor regains focus */
export function setActiveSubEditor(editor: Editor | null): void {
  if (active === editor) return
  active = editor
  emit(false)
}

/** deactivate a sub-editor that is being destroyed */
export function dropActiveSubEditor(editor: Editor): void {
  if (active === editor) {
    active = null
    emit(false)
  }
}

/** sub-editors call this on every transaction so the ribbon re-renders */
export function notifySubEditorState(docChanged: boolean): void {
  emit(docChanged)
}

/** App subscribes to re-render the ribbon and mark the document dirty */
export function subscribeSubEditorState(fn: Listener): () => void {
  listeners.add(fn)
  return () => {
    listeners.delete(fn)
  }
}

/** a text box's editor and the call that writes its text back into the document */
export interface TextboxEditor {
  editor: Editor
  commit(): void
  /** text mode on, as a double-click makes it, or off, which commits */
  setEditing(editing: boolean): void
}

const textboxEditors = new Set<TextboxEditor>()

export function trackTextboxEditor(entry: TextboxEditor): () => void {
  textboxEditors.add(entry)
  return () => {
    textboxEditors.delete(entry)
  }
}

/** the text box editors under `root`, in the order their boxes stand on the page */
export function textboxEditorsIn(root: Node): TextboxEditor[] {
  return [...textboxEditors]
    .filter(({ editor }) => !editor.isDestroyed && root.contains(editor.view.dom))
    .sort((a, b) =>
      a.editor.view.dom.compareDocumentPosition(b.editor.view.dom) &
      Node.DOCUMENT_POSITION_FOLLOWING
        ? -1
        : 1,
    )
}

/** the text box in text mode holding `target`: it becomes the one the commands act on, whether or not it has the focus */
export function textModeBoxAt(root: Node, target: Node): Editor | null {
  const box = textboxEditorsIn(root).find(
    ({ editor }) => editor.isEditable && editor.view.dom.contains(target),
  )?.editor
  if (!box) return null
  setActiveSubEditor(box)
  return box
}
