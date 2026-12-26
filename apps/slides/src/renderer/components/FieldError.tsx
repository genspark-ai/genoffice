import { useEffect, useLayoutEffect, useRef } from 'react'

/**
 * The place under a field for what is wrong with it: one line. A group keeps room for one, at its end;
 * for a field further up the line moves under that field and the rows below it move into the room, so
 * the dialog keeps its height. The field names `id` in aria-describedby while the error is about it.
 * The sentence starts at that field; where it would not fit it ends with the field, so that it is
 * still under it, and else it starts at the first field of the row.
 */
export function FieldError({
  id,
  error,
  sentences = [],
  place,
  moved = false,
  along = false,
  remark = false,
}: {
  id: string
  error: string | null
  /** every sentence the place can show: the dialog is as wide as they need */
  sentences?: readonly string[]
  /** between two rows (only with an error), at the end of a group, or the last thing above the buttons */
  place?: 'row' | 'end' | 'last'
  /** the line of the group is at a field further up */
  moved?: boolean
  /** the row above does not start with its field: the sentence never starts before the first one */
  along?: boolean
  /** the sentence is about a result that still stands, not a fault: in the text colour, said politely */
  remark?: boolean
}) {
  const ref = useRef<HTMLDivElement>(null)
  useLayoutEffect(() => {
    const slot = ref.current
    const line = slot?.querySelector<HTMLElement>('.dlg-error')
    if (!slot || !line) return
    line.style.marginInlineStart = ''
    const input = slot.closest('.modal')?.querySelector(`[aria-describedby="${id}"]`)
    const room = slot.getBoundingClientRect()
    const rtl = getComputedStyle(slot).direction === 'rtl'
    const text = document.createRange()
    text.selectNodeContents(line)
    const width = text.getBoundingClientRect?.().width ?? 0
    /** where an element starts and ends, from the start of the line */
    const span = (el: Element | null | undefined) => {
      if (!el) return null
      const box = el.getBoundingClientRect()
      return rtl
        ? { start: room.right - box.right, end: room.right - box.left }
        : { start: box.left - room.left, end: box.right - room.left }
    }
    const field = span(input?.closest('.spin-field') ?? input)
    const first = span(along ? slot.previousElementSibling?.querySelector('.spin-field') : slot)
    const start = [field?.start, field && field.end - width, first?.start].find(
      (at) => at != null && at >= 0 && at + width <= room.width,
    )
    if (start) line.style.marginInlineStart = `${start}px`
  })
  // in a short window the fields scroll: the sentence must not lie under the edge
  useEffect(() => {
    if (error !== null) ref.current?.scrollIntoView?.({ block: 'nearest' })
  }, [error])
  if (moved || (place === 'row' && error === null)) return null
  const classes = ['dlg-error-slot']
  if (!sentences.length) classes.push('one-line')
  if (place) classes.push('in-gap', `at-${place}`)
  if (along) classes.push('along')
  return (
    <div className={classes.join(' ')} ref={ref}>
      {sentences.map((sentence) => (
        <p key={sentence} className="dlg-error-size" aria-hidden="true">
          {sentence}
        </p>
      ))}
      {error !== null && (
        <p
          id={id}
          className={remark ? 'dlg-error dlg-remark' : 'dlg-error'}
          role={remark ? 'status' : 'alert'}
        >
          {error}
        </p>
      )}
    </div>
  )
}
