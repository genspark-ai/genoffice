/**
 * Remove Background takes away what is like the picture's edge and joined to it. On a
 * photograph the tolerance the dialog starts at can take all of it, and Apply would leave an
 * empty frame. This tells that result from a small subject on a plain background, where
 * nearly everything is meant to go. Pure functions, no DOM: every Remove Background dialog of
 * the suite asks here, each with the pixels of its own preview.
 */

/** Alpha below this does not show (the cutout treats it as already transparent). */
const ALPHA_SHOWN = 16

/**
 * A tolerance that takes a plain background and little else: what it leaves is the picture's
 * subject. A flat or softly lit background is gone by 8, well before a photograph is.
 */
export const SUBJECT_TOLERANCE = 10

/** What is left is next to nothing at one part in this many of the picture, and of its subject. */
const BLOCK = { picture: 1000, subject: 50 }
/** From here it may be: a twentieth of the picture, a third of its subject. */
const WARN = { picture: 20, subject: 3 }

/** `block`: Apply would leave next to nothing. `warn`: it may, and the picture cannot say. */
export type CutoutGuard = 'block' | 'warn'

export interface CutoutCounts {
  /** pixels the picture shows before anything is removed */
  shown: number
  /** of those, the ones the current tolerance leaves */
  kept: number
  /** the ones SUBJECT_TOLERANCE leaves */
  subject: number
}

/** how many pixels of an RGBA array show */
export function shownPixels(data: Uint8ClampedArray): number {
  let count = 0
  for (let i = 3; i < data.length; i += 4) if (data[i]! >= ALPHA_SHOWN) count++
  return count
}

/**
 * Whether the current result removes nearly the whole picture. A small subject on a plain
 * background keeps its subject whatever share of the picture that is, so it passes; a result
 * with nothing left never does.
 */
export function cutoutGuard({ shown, kept, subject }: CutoutCounts): CutoutGuard | null {
  if (shown <= 0) return null
  if (kept <= 0) return 'block'
  // a tolerance under the subject's own leaves more than the subject, and is within neither
  const within = (part: { picture: number; subject: number }) =>
    kept * part.picture <= shown && kept * part.subject <= subject
  if (within(BLOCK)) return 'block'
  if (within(WARN)) return 'warn'
  return null
}

/**
 * A preview that is a scaled-down copy cannot say whether a subject of fewer pixels than this
 * is still there: scaling blends it into the background, and the picture itself may keep it.
 */
const PREVIEW_SEES = 16

/** The picture itself, for a dialog whose preview is a scaled-down copy of it. */
export interface CutoutPicture {
  /** the pixels of the picture */
  data: Uint8ClampedArray
  /** what SUBJECT_TOLERANCE leaves of the picture; asked for once, and only when it decides */
  subject: () => Uint8ClampedArray
}

/** What a dialog asks of one picture. */
export interface CutoutJudge {
  /** what to say about a result of the preview, as the slider moves */
  (result: Uint8ClampedArray): CutoutGuard | null
  /**
   * Whether the result about to be applied leaves next to nothing. It is the picture's own
   * result that is counted, so Apply cannot get ahead of a preview that is a frame behind,
   * nor be refused for what only a scaled-down preview has lost.
   */
  refuses(applied: Uint8ClampedArray): boolean
}

/**
 * The guard of one picture, for a dialog to ask as its slider moves: what the preview shows
 * and what SUBJECT_TOLERANCE leaves of it are counted once, here; each result is then judged
 * against them. `picture` is given when the preview is a scaled-down copy: a refusal such a
 * preview cannot be sure of becomes a notice, and Apply is judged on the picture itself.
 */
export function cutoutGuardOf(
  preview: Uint8ClampedArray,
  subject: Uint8ClampedArray,
  picture?: CutoutPicture,
): CutoutJudge {
  const counts = { shown: shownPixels(preview), subject: shownPixels(subject) }
  let pictureShown: number | null = null
  let pictureSubject: number | null = null
  // the same two counts of what is applied: the picture's own, else the preview is the picture
  const shownOf = () => (picture ? (pictureShown ??= shownPixels(picture.data)) : counts.shown)
  const subjectOf = () =>
    picture ? (pictureSubject ??= shownPixels(picture.subject())) : counts.subject

  const judge = (result: Uint8ClampedArray): CutoutGuard | null => {
    const said = cutoutGuard({ ...counts, kept: shownPixels(result) })
    if (said !== 'block' || !picture || counts.subject >= PREVIEW_SEES) return said
    // the preview shows no subject to speak of: a picture without one is refused as it is,
    // one with a subject too small for the preview may still keep it
    return subjectOf() > 0 ? 'warn' : 'block'
  }
  judge.refuses = (applied: Uint8ClampedArray): boolean => {
    const kept = shownPixels(applied)
    if (kept <= 0) return shownOf() > 0
    // more than a thousandth is left: not refused, whatever the subject is
    if (kept * BLOCK.picture > shownOf()) return false
    return cutoutGuard({ shown: shownOf(), kept, subject: subjectOf() }) === 'block'
  }
  return judge
}
