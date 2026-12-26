import { useState } from 'react'

/// An error of a dialog and the field it is about; null when no field is wrong.
export interface FieldFailure<F extends string> {
  readonly field: F | null
  readonly text: string
}

interface FieldMarks {
  readonly 'aria-invalid'?: true
  readonly 'aria-describedby'?: string
}

interface ErrorSlot<F extends string> {
  /// The line's place after a field, or `'end'` for the place without an error.
  readonly slot: (place: F | 'end') => React.JSX.Element | null
  /// Marks the wrong control and names its error.
  readonly invalid: (field: F) => FieldMarks
}

/// Not useId: a chart's panel is a React root of its own and would repeat the ids of the app.
let slotCount = 0

/// In a short window the line can be outside the part that is scrolled into view.
function reveal(line: HTMLElement | null): void {
  line?.scrollIntoView?.({ block: 'nearest' })
}

/// The line itself; without a text it only keeps the room.
export function ErrorLine({
  id,
  text,
}: {
  readonly id?: string | undefined
  readonly text?: string | undefined
}): React.JSX.Element {
  return (
    <div className="dlg-error-slot" id={id}>
      {text !== undefined && (
        <p ref={reveal} className="dlg-error" role="alert" title={text}>
          {text}
        </p>
      )}
    </div>
  )
}

/// For fields that can be wrong at the same time: a line under each, and the marks of its control.
export function useErrorLines(): {
  readonly line: (field: string, text: string | undefined) => React.JSX.Element | null
  readonly marks: (field: string, text: string | undefined) => FieldMarks
} {
  const [id] = useState(() => `dlg-error-${(slotCount += 1)}`)
  return {
    line: (field, text) =>
      text === undefined ? null : <ErrorLine id={`${id}-${field}`} text={text} />,
    marks: (field, text) =>
      text === undefined ? {} : { 'aria-invalid': true, 'aria-describedby': `${id}-${field}` },
  }
}

/**
 * The one line a dialog keeps for its error, 2px under the wrong field and 5px
 * or more over what follows (dialogs.css). Without an error it stands at the end of
 * the fields; with one it moves under the wrong field, so the dialog keeps its
 * height. The texts are written to fit the line; a longer one is cut and
 * readable as a tooltip.
 */
export function useErrorSlot<F extends string>(failure: FieldFailure<F> | null): ErrorSlot<F> {
  const [id] = useState(() => `dlg-error-${(slotCount += 1)}`)
  const place = failure?.field ?? 'end'
  return {
    slot: (at) => (at !== place ? null : <ErrorLine id={id} text={failure?.text} />),
    invalid: (field) =>
      failure?.field === field ? { 'aria-invalid': true, 'aria-describedby': id } : {},
  }
}

/// An error that lasts as long as the input it was reported for: the same input would fail again.
export function useInputError<E>(
  input: readonly unknown[],
): readonly [E | null, (error: E | null) => void] {
  const key = JSON.stringify(input)
  const [failed, setFailed] = useState<{ readonly key: string; readonly error: E } | null>(null)
  return [
    failed?.key === key ? failed.error : null,
    (error) => setFailed(error === null ? null : { key, error }),
  ]
}

/// The texts that take turns in one place, which is as high as the highest.
export function TextStack({
  texts,
  shown,
}: {
  readonly texts: readonly string[]
  readonly shown: string
}): React.JSX.Element {
  return (
    <div className="dlg-text-stack">
      {texts.map((text) => (
        <p key={text} className="dlg-note" aria-hidden="true" data-text={text} />
      ))}
      <p className="dlg-note" role="status">
        {shown}
      </p>
    </div>
  )
}
