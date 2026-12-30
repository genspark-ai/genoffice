import type { TextboxDisplay } from '@genoffice/docx-engine'
import { NodeSelection, Plugin, Selection, type EditorState } from '@tiptap/pm/state'
import type { EditorView } from '@tiptap/pm/view'
import { setActiveSubEditor, textboxEditorsIn, type TextboxEditor } from './active-editor'
import { selectedBoxIndex } from './selected-box'

/** a key that puts text in the document, an input method's keys included */
export const typesText = (event: KeyboardEvent): boolean =>
  event.isComposing ||
  event.keyCode === 229 ||
  (event.key.length === 1 && !event.metaKey && (!event.ctrlKey || event.altKey))

const shapeSelected = (state: EditorState): boolean => {
  const { selection } = state
  if (!(selection instanceof NodeSelection)) return false
  const boxes = selection.node.attrs.textboxes as TextboxDisplay[] | null | undefined
  const box = boxes?.[selectedBoxIndex(state)]
  return !!box && !box.picture
}

const selectedEntry = (view: EditorView): TextboxEditor | null => {
  if (!shapeSelected(view.state)) return null
  const dom = view.nodeDOM(view.state.selection.from)
  if (!(dom instanceof HTMLElement)) return null
  const box = dom.querySelectorAll('.doc-textbox')[selectedBoxIndex(view.state)]
  return (box && textboxEditorsIn(box)[0]) || null
}

const caretAtEnd = ({ editor }: TextboxEditor) => {
  const { state, view } = editor
  view.dispatch(state.tr.setSelection(Selection.atEnd(state.doc)))
  view.focus()
}

/** on the page while a selected shape's text holds the focus: the shape keeps its frame and grips */
const READY_CLASS = 'shape-caret-ready'

const CLIPBOARD = ['copy', 'cut', 'paste'] as const
const INPUT = ['compositionstart', 'beforeinput'] as const

/**
 * Typing with a shape selected goes in the shape, after its text: left to
 * ProseMirror it would replace the shape. An input method drops its first
 * letter when the focus moves under it, so the shape's text holds the focus,
 * without a visible caret, from the moment the shape is selected. Until text is
 * typed the shape is still what is selected: other keys and the clipboard go to
 * the document. A shape that takes no text (a line, a box shown read-only)
 * stays as it is.
 */
export function typeIntoShapePlugin(): Plugin {
  return new Plugin({
    props: {
      // what an input method composes arrives here
      handleTextInput: (view) => shapeSelected(view.state),
      handleDOMEvents: {
        keydown(view, event) {
          if (!view.editable || !typesText(event) || event.target !== view.dom) return false
          if (!shapeSelected(view.state)) return false
          const entry = selectedEntry(view)
          if (!entry) {
            event.preventDefault()
            return true
          }
          entry.setEditing(true)
          caretAtEnd(entry)
          return true
        },
      },
    },
    view(view) {
      let ready: TextboxEditor | null = null
      let timer: ReturnType<typeof setTimeout> | undefined
      let pressed = false
      let modifier = false

      const release = () => {
        const entry = ready
        ready = null
        view.dom.classList.remove(READY_CLASS)
        if (!entry || entry.editor.isDestroyed) return
        entry.editor.view.dom.style.caretColor = ''
        if (!entry.editor.view.dom.closest('.doc-content-editing'))
          entry.editor.setEditable(false, false)
      }
      const toDocument = () => {
        release()
        view.focus()
      }
      const prepare = () => {
        if (view.isDestroyed || ready || pressed || modifier || !view.editable) return
        if (document.activeElement !== view.dom) return
        const entry = selectedEntry(view)
        if (!entry) return
        entry.editor.setEditable(true, false)
        entry.editor.view.dom.style.caretColor = 'transparent'
        caretAtEnd(entry)
        // the commands still act on the shape, not on its text
        setActiveSubEditor(null)
        ready = entry
        view.dom.classList.add(READY_CLASS)
      }
      const schedule = () => {
        clearTimeout(timer)
        timer = setTimeout(prepare)
      }
      const startTyping = () => {
        const entry = ready
        if (!entry) return
        ready = null
        view.dom.classList.remove(READY_CLASS)
        entry.editor.view.dom.style.caretColor = ''
        entry.setEditing(true)
        setActiveSubEditor(entry.editor)
      }
      const inReady = (event: Event) =>
        !!ready && !ready.editor.isDestroyed && ready.editor.view.dom.contains(event.target as Node)

      const onKeyDown = (event: KeyboardEvent) => {
        if (event.key === 'Meta' || event.key === 'Control') {
          modifier = true
          if (inReady(event)) toDocument()
          return
        }
        if (!inReady(event) || event.key === 'Shift' || event.key === 'Alt') return
        if (event.key === 'CapsLock') return
        if (typesText(event)) {
          startTyping()
          return
        }
        event.stopImmediatePropagation()
        toDocument()
        // the browser's own part of a shortcut (copy, paste) still runs, on the document
        const free = view.dom.dispatchEvent(new KeyboardEvent('keydown', event))
        if (!free || !(event.metaKey || event.ctrlKey)) event.preventDefault()
        schedule()
      }
      const onKeyUp = (event: KeyboardEvent) => {
        if (event.key !== 'Meta' && event.key !== 'Control') return
        modifier = false
        schedule()
      }
      const onClipboard = (event: Event) => {
        if (!inReady(event)) return
        event.preventDefault()
        event.stopImmediatePropagation()
        toDocument()
        const { clipboardData } = event as ClipboardEvent
        view.dom.dispatchEvent(
          new ClipboardEvent(event.type, { clipboardData, bubbles: true, cancelable: true }),
        )
        schedule()
      }
      const onInput = (event: Event) => {
        if (inReady(event)) startTyping()
      }
      const onFocusOut = (event: Event) => {
        if (inReady(event)) release()
      }
      const onPress = () => {
        pressed = true
      }
      const onRelease = () => {
        pressed = false
        schedule()
      }
      const onWindowBlur = () => {
        modifier = false
        pressed = false
      }

      const { dom } = view
      dom.addEventListener('keydown', onKeyDown, true)
      for (const type of CLIPBOARD) dom.addEventListener(type, onClipboard, true)
      for (const type of INPUT) dom.addEventListener(type, onInput, true)
      dom.addEventListener('focusout', onFocusOut, true)
      dom.addEventListener('focus', schedule)
      window.addEventListener('keyup', onKeyUp, true)
      window.addEventListener('mousedown', onPress, true)
      window.addEventListener('mouseup', onRelease, true)
      window.addEventListener('dragend', onRelease, true)
      window.addEventListener('blur', onWindowBlur)
      return {
        update() {
          if (ready && selectedEntry(view) !== ready) {
            const held = ready.editor.isDestroyed || ready.editor.view.hasFocus()
            release()
            if (held) view.focus()
          }
          schedule()
        },
        destroy() {
          clearTimeout(timer)
          release()
          dom.removeEventListener('keydown', onKeyDown, true)
          for (const type of CLIPBOARD) dom.removeEventListener(type, onClipboard, true)
          for (const type of INPUT) dom.removeEventListener(type, onInput, true)
          dom.removeEventListener('focusout', onFocusOut, true)
          dom.removeEventListener('focus', schedule)
          window.removeEventListener('keyup', onKeyUp, true)
          window.removeEventListener('mousedown', onPress, true)
          window.removeEventListener('mouseup', onRelease, true)
          window.removeEventListener('dragend', onRelease, true)
          window.removeEventListener('blur', onWindowBlur)
        },
      }
    },
  })
}
