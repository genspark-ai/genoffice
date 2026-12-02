/**
 * AutoCorrect in a plain text field (the notes): the same corrections the slide
 * editor makes as a character is typed, less the ones that need formatting.
 */
import { useCallback, useRef } from 'react'
import {
  autocorrectEdit,
  autocorrectExceptions,
  autocorrectPrefs,
  replaceEntries,
} from './autocorrect'

let correcting = false

/** True when the keystroke was replaced by a correction (one native edit, so the field's undo takes it back). */
export function autocorrectField(field: HTMLTextAreaElement, typed: string): boolean {
  if (correcting || field.selectionStart !== field.selectionEnd) return false
  const caret = field.selectionStart
  const text = field.value
  const before = text.slice(text.lastIndexOf('\n', caret - 1) + 1, caret)
  const edit = autocorrectEdit(
    before,
    typed,
    autocorrectPrefs(),
    replaceEntries(),
    autocorrectExceptions(),
  )
  if (!edit || edit.link) return false
  field.setSelectionRange(caret - edit.remove, caret)
  correcting = true
  try {
    document.execCommand('insertText', false, edit.insert)
  } finally {
    correcting = false
  }
  return true
}

/** a ref for a textarea whose typing is autocorrected */
export function useFieldAutocorrect(): (field: HTMLTextAreaElement | null) => void {
  const detach = useRef<(() => void) | null>(null)
  return useCallback((field) => {
    detach.current?.()
    detach.current = null
    if (!field) return
    const onBeforeInput = (ev: InputEvent) => {
      if (
        ev.inputType === 'insertText' &&
        ev.data &&
        !ev.isComposing &&
        autocorrectField(field, ev.data)
      )
        ev.preventDefault()
    }
    field.addEventListener('beforeinput', onBeforeInput)
    detach.current = () => field.removeEventListener('beforeinput', onBeforeInput)
  }, [])
}
