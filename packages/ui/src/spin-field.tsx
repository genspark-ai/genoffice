import { useRef } from 'react'
import type { KeyboardEvent, ReactNode } from 'react'

export type StepDirection = 1 | -1

/** The next value on the step grid, as Word's spinner goes: 8 pt steps up to 12 and down to 6 */
export function stepOnGrid(
  value: number,
  direction: StepDirection,
  { step, min, max }: { step: number; min: number; max: number },
): number {
  const slots = value / step
  const next = direction > 0 ? Math.floor(slots + 1e-6) + 1 : Math.ceil(slots - 1e-6) - 1
  const stepped = Math.round(next * step * 100) / 100
  // a value already past a bound stays where it is instead of jumping back to it
  return direction > 0
    ? Math.max(value, Math.min(max, stepped))
    : Math.min(value, Math.max(min, stepped))
}

/**
 * A field with its unit and Word's up / down arrows in one box. The arrows do what the arrow keys
 * do in the field: `onStep` when given, else the field's own key handling (LengthInput).
 */
export function SpinField({
  unit,
  disabled,
  onStep,
  children,
}: {
  unit?: string | undefined
  disabled?: boolean | undefined
  onStep?: (direction: StepDirection) => void
  /** the input */
  children: ReactNode
}) {
  const ref = useRef<HTMLSpanElement>(null)
  const press = (direction: StepDirection) => {
    const input = ref.current?.querySelector('input')
    if (!input) return
    input.focus()
    if (onStep) onStep(direction)
    else
      input.dispatchEvent(
        new KeyboardEvent('keydown', {
          key: direction > 0 ? 'ArrowUp' : 'ArrowDown',
          bubbles: true,
          cancelable: true,
        }),
      )
  }
  const onKeyDown = (e: KeyboardEvent) => {
    if (!onStep || (e.key !== 'ArrowUp' && e.key !== 'ArrowDown')) return
    e.preventDefault()
    onStep(e.key === 'ArrowUp' ? 1 : -1)
  }
  const arrow = (direction: StepDirection) => (
    <button
      type="button"
      tabIndex={-1}
      disabled={disabled}
      data-step={direction > 0 ? 'up' : 'down'}
      // the field keeps the focus and its half-typed text
      onMouseDown={(e) => e.preventDefault()}
      onClick={() => press(direction)}
    >
      <svg width="8" height="5" viewBox="0 0 8 5" fill="none">
        <path
          d={direction > 0 ? 'M1 4l3-3 3 3' : 'M1 1l3 3 3-3'}
          stroke="currentColor"
          strokeWidth="1.5"
          strokeLinecap="round"
          strokeLinejoin="round"
        />
      </svg>
    </button>
  )
  return (
    <span className={`spin-field${disabled ? ' disabled' : ''}`} ref={ref} onKeyDown={onKeyDown}>
      {children}
      {unit && <span className="spin-unit">{unit}</span>}
      {/* the arrow keys already do this for a screen reader */}
      <span className="spin-arrows" aria-hidden="true">
        {arrow(1)}
        {arrow(-1)}
      </span>
    </span>
  )
}
