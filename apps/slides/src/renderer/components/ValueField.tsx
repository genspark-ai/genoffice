import { useEffect, useRef, useState } from 'react'
import { SpinField, type StepDirection } from '@genoffice/ui'

type Next = (from: number, direction: StepDirection) => number

/** The step just sent stands in for the model until the model has it, but no longer than this. */
const IN_FLIGHT_MS = 1000

/**
 * A number with its unit in the shared field box: taken on Enter and on leaving the field, stepped
 * by its arrows and by the arrow keys. It always shows what the model has, or what is being typed.
 */
export function ValueField({
  value,
  format,
  parse,
  next,
  keyNext = next,
  refuse,
  onCommit,
}: {
  value: number
  format: (value: number) => string
  /** null: not a value this field takes */
  parse: (raw: string) => number | null
  next: Next
  /** what the arrow keys do, where that is another step than the arrows of the field */
  keyNext?: Next
  /** true: this keystroke is not let in */
  refuse?: (raw: string) => boolean
  onCommit: (value: number) => void
}) {
  const display = format(value)
  const ref = useRef<HTMLInputElement>(null)
  const [typed, setTyped] = useState(false)
  const before = useRef(display)
  const sent = useRef<{ value: number; over: string; at: number } | null>(null)
  useEffect(() => {
    if (typed) return
    before.current = display
    if (ref.current) ref.current.value = display
  }, [display, typed])

  const step = (direction: StepDirection, by: Next) => {
    const last = sent.current
    const inFlight =
      last && last.over === display && performance.now() - last.at < IN_FLIGHT_MS ? last : null
    const from = (typed ? parse(ref.current?.value ?? '') : null) ?? inFlight?.value ?? value
    const to = by(from, direction)
    setTyped(false)
    if (to === from && !typed) return
    sent.current = { value: to, over: display, at: performance.now() }
    onCommit(to)
  }

  return (
    <SpinField onStep={(direction) => step(direction, next)}>
      <input
        ref={ref}
        type="text"
        inputMode="decimal"
        defaultValue={display}
        // nothing half-typed here: Undo is the deck's
        data-deck-undo-ready={typed ? undefined : 'true'}
        onChange={(e) => {
          const raw = e.target.value
          if (refuse?.(raw)) {
            e.target.value = before.current
            return
          }
          before.current = raw
          setTyped(true)
        }}
        onKeyDown={(e) => {
          if (e.key === 'Enter') {
            // taken here: past the blur it would open the text of the selected shape
            e.preventDefault()
            e.currentTarget.blur()
          } else if (keyNext !== next && (e.key === 'ArrowUp' || e.key === 'ArrowDown')) {
            e.preventDefault()
            e.stopPropagation()
            step(e.key === 'ArrowUp' ? 1 : -1, keyNext)
          }
        }}
        onBlur={(e) => {
          if (!typed) return
          setTyped(false)
          const raw = e.target.value.trim()
          const taken = raw === display ? null : parse(raw)
          if (taken !== null) onCommit(taken)
        }}
      />
    </SpinField>
  )
}
