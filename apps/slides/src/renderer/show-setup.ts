import type { ShowSetup } from '../shared/ipc'

/** Set Up Show's "From … To …": whole slide numbers within the deck, first not after last. */
export function parseSlideRange(from: string, to: string, slideCount: number): ShowSetup['range'] {
  const whole = (text: string) => (/^\s*\d+\s*$/.test(text) ? Number(text) : NaN)
  const start = whole(from)
  const end = whole(to)
  return start >= 1 && end >= start && end <= slideCount ? { start, end } : null
}
