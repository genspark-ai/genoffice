/** The line under a field that says what is wrong with it. Every text it may show is laid out unseen,
    so the dialog keeps its height in every language when one appears. */
export function FieldError({
  id,
  error,
  reserve,
  inside = false,
}: {
  /** for the field's aria-describedby */
  id: string
  error: string | null
  /** the texts that can appear here */
  reserve: readonly string[]
  /** more rows of the group follow */
  inside?: boolean
}): React.JSX.Element {
  return (
    <div className={`pdf-field-error${inside ? ' is-inside' : ''}`} id={id}>
      {reserve.map((text) => (
        <p key={text} aria-hidden="true">
          {text}
        </p>
      ))}
      {error && <p role="alert">{error}</p>}
    </div>
  )
}

/**
 * The error line of a group with several fields. It stands right after the wrong one; without an
 * error its room stands after the last row, so the dialog keeps its height and its width.
 */
export const errorSlot =
  <F extends string>(
    id: string,
    last: F,
    reserve: readonly string[],
    error: { field: F; text: string } | null,
  ) =>
  (at: F): React.JSX.Element | null =>
    at !== (error?.field ?? last) ? null : (
      <FieldError id={id} error={error?.text ?? null} reserve={reserve} inside={at !== last} />
    )

/** A ref for the element around a shared Dropdown, which has no prop for aria-describedby */
export const describeDropdown =
  (id: string | undefined) =>
  (root: HTMLElement | null): void => {
    const button = root?.querySelector('.gs-dd-btn')
    if (id) button?.setAttribute('aria-describedby', id)
    else button?.removeAttribute('aria-describedby')
  }
