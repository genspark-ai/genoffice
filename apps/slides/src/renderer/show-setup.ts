import type { ShowSetup } from '../shared/ipc'
import { fieldReason, typedNumber } from './field-reason'
import type { TFunc } from './i18n/locale'

const slideNumber = (text: string, slideCount: number): number | null => {
  const n = /^\s*\d+\s*$/.test(text) ? Number(text) : 0
  return n >= 1 && n <= slideCount ? n : null
}

/**
 * Which end of "From … To …" is wrong, in Set Up Show and Print: the one that is empty or not a
 * slide of the deck; both only when each is a slide but the first comes after the last.
 */
export function slideRangeErrors(
  from: string,
  to: string,
  slideCount: number,
): { from: boolean; to: boolean } {
  const start = slideNumber(from, slideCount)
  const end = slideNumber(to, slideCount)
  const crossed = start !== null && end !== null && start > end
  return { from: start === null || crossed, to: end === null || crossed }
}

/** "From … To …": whole slide numbers within the deck, first not after last. */
export function parseSlideRange(from: string, to: string, slideCount: number): ShowSetup['range'] {
  const wrong = slideRangeErrors(from, to, slideCount)
  return wrong.from || wrong.to ? null : { start: Number(from), end: Number(to) }
}

/** The sentence for the range, and the end it is about: the first that is wrong */
export function slideRangeReason(
  t: TFunc,
  from: string,
  to: string,
  slideCount: number,
): { end: 'from' | 'to'; reason: string } | null {
  const wrong = slideRangeErrors(from, to, slideCount)
  if (!wrong.from && !wrong.to) return null
  const end = wrong.from ? 'from' : 'to'
  const text = end === 'from' ? from : to
  const reason =
    slideNumber(text, slideCount) === null
      ? fieldReason(t, typedNumber(text), { min: 1, max: slideCount, whole: true })
      : t('ribbonFieldFromTo')
  return { end, reason }
}
