import { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import type { KeyboardEvent, RefObject } from 'react'
import {
  MAX_LABEL_LENGTH,
  placeholderSource,
  sanitizeLabel,
} from '@genoffice/agent-core/redact-core'
import { useImeEnterGuard } from './ime-enter'

/**
 * The label field of a "hide from the model" dialog.
 *
 * The label is sanitised as it is typed, the `{{placeholder}}` the model will
 * see is shown live so the reader knows what they are about to expose before
 * committing, the input is capped and selected on open, Enter submits (not the
 * one that confirms an IME candidate), and the primary button is dead while the
 * label is empty.
 */

export interface RedactLabelField {
  value: string
  setValue: (next: string) => void
  /** the label as it will be stored, and as the model will see it named */
  label: string
  /** `{{label}}`, live, or the private fallback when the field is empty */
  marker: string
  /** true while there is nothing worth submitting */
  empty: boolean
  inputRef: RefObject<HTMLInputElement | null>
  onKeyDown: (event: KeyboardEvent<HTMLInputElement>) => void
  onCompositionStart: () => void
  onCompositionEnd: () => void
  /** the input's `maxLength`, so the cap is stated in one place too */
  maxLength: number
}

export function useRedactLabelField(
  seed: string,
  onSubmit: (label: string) => void,
): RedactLabelField {
  const [value, setValue] = useState(seed)
  const inputRef = useRef<HTMLInputElement>(null)
  const ime = useImeEnterGuard()

  useEffect(() => {
    inputRef.current?.focus()
    inputRef.current?.select()
  }, [])

  const label = useMemo(() => sanitizeLabel(value), [value])

  const onKeyDown = useCallback(
    (event: KeyboardEvent<HTMLInputElement>) => {
      if (event.key !== 'Enter' || ime.isImeConfirm(event.nativeEvent)) return
      if (sanitizeLabel(value) !== '') {
        // the sanitised label, not the typed one: what the reader typed may
        // carry characters the carrier cannot hold
        event.preventDefault()
        onSubmit(sanitizeLabel(value))
      }
    },
    [ime, onSubmit, value],
  )

  return {
    value,
    setValue,
    label,
    marker: placeholderSource(label),
    empty: label === '',
    inputRef,
    onKeyDown,
    onCompositionStart: ime.handleCompositionStart,
    onCompositionEnd: ime.handleCompositionEnd,
    maxLength: MAX_LABEL_LENGTH,
  }
}
