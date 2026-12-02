import type { NotesPageFrames } from './ipc'
import { NOTES_PAGE, NOTES_VIEW, notesPageBoxes } from './print-html'

export { NOTES_VIEW, notesPageBoxes }

export interface NotesPageLayout {
  /** px per inch of the page as shown */
  scale: number
  pageW: number
  pageH: number
  /** the slide image, placed on the page */
  slideX: number
  slideY: number
  slideW: number
  slideH: number
  /** the notes box, placed on the page */
  notesX: number
  notesY: number
  notesW: number
  notesH: number
  fontPx: number
}

const EMU_PER_INCH = 914400

/**
 * The Notes Page view's page, scaled to fit the space it is given. With a notes
 * master the page has the master's proportions and its two boxes.
 */
export function notesPageLayout(
  availW: number,
  availH: number,
  slideRatio: number,
  frames?: NotesPageFrames | null,
): NotesPageLayout {
  const inW = frames ? frames.page.cx / EMU_PER_INCH : NOTES_PAGE.width
  const inH = frames ? frames.page.cy / EMU_PER_INCH : NOTES_PAGE.height
  const boxes = notesPageBoxes(frames)
  const scale = Math.max(24, Math.min(availW / inW, availH / inH))
  const pageW = inW * scale
  const pageH = inH * scale
  const boxW = boxes.slide.w * pageW
  const boxH = boxes.slide.h * pageH
  const slideW = Math.min(boxW, boxH * slideRatio)
  const slideH = slideW / slideRatio
  return {
    scale,
    pageW: Math.round(pageW),
    pageH: Math.round(pageH),
    slideX: Math.round(boxes.slide.x * pageW + (boxW - slideW) / 2),
    slideY: Math.round(boxes.slide.y * pageH + (boxH - slideH) / 2),
    slideW: Math.round(slideW),
    slideH: Math.round(slideH),
    notesX: Math.round(boxes.notes.x * pageW),
    notesY: Math.round(boxes.notes.y * pageH),
    notesW: Math.round(boxes.notes.w * pageW),
    notesH: Math.round(boxes.notes.h * pageH),
    fontPx: (NOTES_PAGE.fontPt / 72) * scale,
  }
}

/**
 * Which way a key turns the Notes Page view, or null when the key is not the
 * view's: a dialog is open, the focus is in some other field, or it is an
 * arrow key typed in the notes.
 */
export function notesPageKeyStep(
  key: string,
  at: { overlayOpen: boolean; inField: boolean; inNotes: boolean },
): -1 | 1 | null {
  if (at.overlayOpen || (at.inField && !at.inNotes)) return null
  if (key === 'PageDown') return 1
  if (key === 'PageUp') return -1
  if (at.inNotes) return null
  if (key === 'ArrowDown' || key === 'ArrowRight') return 1
  if (key === 'ArrowUp' || key === 'ArrowLeft') return -1
  return null
}
