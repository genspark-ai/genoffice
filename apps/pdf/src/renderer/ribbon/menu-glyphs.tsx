import type { ReactNode } from 'react'
import { OFFICE_GLYPHS } from '@genoffice/ui/office-glyphs'
import type { Glyph } from '@genoffice/ui/word-glyph'
import type { PdfConvertFormat } from '../../shared/ipc'
import type { RedactPattern } from '../redact-patterns'
import type { Arrange } from './host'

/**
 * The 16px glyphs of the ribbon's dropdown rows, one table per menu so a new
 * entry without a glyph is a type error. Rows the suite already draws borrow
 * that drawing; the rest are PDF's own, on the rules of pdf-glyphs.tsx.
 */

const row = (body: ReactNode): Glyph => ({ box: 16, body: () => body })
const blue = (d: string) => <path className="wd-s-blue" d={d} />
const page = (on: ReactNode) =>
  row(
    <>
      <path className="wd-f-paper" d="M3.5 1.5h6l3 3v10h-9z" />
      <path d="M9.5 1.5v3h3" />
      {on}
    </>,
  )
/** a card or picture lying on its side */
const card = (on: ReactNode) =>
  row(
    <>
      <rect className="wd-f-paper" x="1.5" y="3.5" width="13" height="9" rx="1" />
      {on}
    </>,
  )

export const CONVERT_GLYPHS: Record<PdfConvertFormat | 'png' | 'jpg', Glyph> = {
  docx: OFFICE_GLYPHS.textFromFile,
  // a sheet of cells
  xlsx: page(blue('M5.5 6.5h5v6h-5zM5.5 9.5h5M8 6.5v6')),
  // a screen on its stand
  pptx: page(blue('M5.5 6.5h5v4h-5zM8 10.5v2M6.5 12.5h3')),
  // an M and a down arrow
  md: card(blue('M4 10V6l2 2 2-2v4M11.5 6v4M10 8.5l1.5 1.5 1.5-1.5')),
  // angle brackets
  html: page(blue('M7 7.5l-1.5 2L7 11.5M9 7.5l1.5 2-1.5 2')),
  // a landscape
  png: card(
    <>
      {blue('M3.5 10.5l3-3 2 2 1.5-1.5 2.5 2.5')}
      <circle className="wd-f-orange-mark" cx="11" cy="6" r="1" style={{ stroke: 'none' }} />
    </>,
  ),
  // a photo print: the picture inside a wide paper border
  jpg: row(
    <>
      <rect className="wd-f-paper" x="2.5" y="1.5" width="11" height="13" />
      <rect className="wd-f-blue-soft wd-s-blue" x="4.5" y="3.5" width="7" height="7" />
    </>,
  ),
}

export const REDACT_GLYPHS: Record<RedactPattern | 'all', Glyph> = {
  // a handset
  phone: row(
    <path
      className="wd-f-paper"
      d="M4 2.5h2l1 3L5.5 7A7 7 0 0 0 9 10.5L10.5 9l3 1v2a1.5 1.5 0 0 1-1.5 1.5A9.5 9.5 0 0 1 2.5 4 1.5 1.5 0 0 1 4 2.5z"
    />,
  ),
  email: OFFICE_GLYPHS.envelope,
  // the stripe across the card and its number
  'credit-card': card(
    <>
      {blue('M2 6.5h12')}
      <path d="M4 10h3" />
    </>,
  ),
  // an identity card: a person beside two lines
  ssn: card(
    <>
      <circle className="wd-s-blue" cx="5.5" cy="6.8" r="1.3" />
      {blue('M3.5 10.5a2 1.6 0 0 1 4 0')}
      <path d="M9.5 6.5h3M9.5 9.5h3" />
    </>,
  ),
  // a calendar leaf with one day marked
  date: row(
    <>
      <rect className="wd-f-paper" x="2.5" y="3.5" width="11" height="10" />
      <path d="M2.5 6.5h11M5.5 2v3M10.5 2v3" />
      <rect
        className="wd-f-blue-mark"
        x="9"
        y="9"
        width="2.5"
        height="2.5"
        style={{ stroke: 'none' }}
      />
    </>,
  ),
  // a bank front
  iban: row(
    <>
      <path className="wd-f-paper" d="M1.5 6.5 8 2.5l6.5 4z" />
      {blue('M3.5 8.5v3M8 8.5v3M12.5 8.5v3')}
      <path d="M1.5 13.5h13" />
    </>,
  ),
  // every line of the list ticked
  all: row(
    <>
      {blue('M1.5 3.5l1 1 2-2M1.5 8l1 1 2-2M1.5 12.5l1 1 2-2')}
      <path d="M7.5 3.5h7M7.5 8h7M7.5 12.5h7" />
    </>,
  ),
}

export const ARRANGE_GLYPHS: Record<Arrange, Glyph> = {
  left: OFFICE_GLYPHS.objLeft,
  centerH: OFFICE_GLYPHS.objCenter,
  right: OFFICE_GLYPHS.objRight,
  top: OFFICE_GLYPHS.objTop,
  centerV: OFFICE_GLYPHS.objMiddle,
  bottom: OFFICE_GLYPHS.objBottom,
  distributeH: OFFICE_GLYPHS.objDistributeH,
  distributeV: OFFICE_GLYPHS.objDistributeV,
  // two boxes and the measure they share
  sameWidth: row(
    <>
      <path className="wd-f-paper" d="M2.5 1.5h11v3h-11zM2.5 11.5h11v3h-11z" />
      {blue('M2.5 8h11M4.5 6l-2 2 2 2M11.5 6l2 2-2 2')}
    </>,
  ),
  sameHeight: row(
    <>
      <path className="wd-f-paper" d="M1.5 2.5h3v11h-3zM11.5 2.5h3v11h-3z" />
      {blue('M8 2.5v11M6 4.5l2-2 2 2M6 11.5l2 2 2-2')}
    </>,
  ),
  // two boxes and an equals sign
  sameSize: row(
    <>
      <path className="wd-f-paper" d="M1.5 4.5h4v7h-4zM10.5 4.5h4v7h-4z" />
      {blue('M7.2 7h1.6M7.2 9h1.6')}
    </>,
  ),
}

/** the entries that open a new block of the Arrange menu */
export const ARRANGE_BLOCKS: ReadonlySet<Arrange> = new Set(['top', 'distributeH', 'sameWidth'])
