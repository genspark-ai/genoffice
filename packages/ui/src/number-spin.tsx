import { useRef } from 'react'
import type { ReactNode } from 'react'
import { SpinField, type StepDirection } from './spin-field'

/** Past React's own watch on `value`, which would take the change for its own and not report it */
function writeValue(input: HTMLInputElement, value: string): void {
  Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(input, value)
}

/** A field that takes any fraction has no grid to step on: it goes by one and keeps its fraction. */
function stepByOne({ value, min, max }: HTMLInputElement, direction: StepDirection): string {
  const from = Number(value)
  const next = Math.round((from + direction) * 1e6) / 1e6
  // a value already past a bound stays where it is
  if (direction > 0) return String(max === '' ? next : Math.max(from, Math.min(next, Number(max))))
  return String(min === '' ? next : Math.min(from, Math.max(next, Number(min))))
}

/**
 * SpinField around a native number input. The arrows step the input by its own min, max and step
 * and report it as typed text, so the input's onChange stays the only place its value is handled.
 */
export function NumberSpin({
  unit,
  disabled,
  onStep,
  children,
}: {
  unit?: string | undefined
  disabled?: boolean | undefined
  /** what a step left in the field, for an input that otherwise takes its value on leaving it */
  onStep?: ((value: string) => void) | undefined
  /** the number input */
  children: ReactNode
}) {
  const ref = useRef<HTMLSpanElement>(null)
  const step = (direction: StepDirection) => {
    const input = ref.current?.querySelector('input')
    if (!input || input.matches(':disabled')) return
    // an empty field shows its default as a number: the first step starts there
    if (!input.value && Number(input.placeholder)) input.value = input.placeholder
    if (input.step === 'any') writeValue(input, stepByOne(input, direction))
    else if (direction > 0) input.stepUp()
    else input.stepDown()
    input.dispatchEvent(new Event('input', { bubbles: true }))
    onStep?.(input.value)
  }
  return (
    <span className="number-spin" ref={ref}>
      <SpinField unit={unit} disabled={disabled} onStep={step}>
        {children}
      </SpinField>
    </span>
  )
}
