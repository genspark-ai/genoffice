import type { ReactNode } from 'react'
import type { LineEnd } from '../shared/board'

/** What an end of a line shows, drawn at the right; the start shows it turned round */
const lineEnds: Record<LineEnd, ReactNode> = {
  none: (
    <>
      <path d="M4 6h40" />
    </>
  ),
  open: (
    <>
      <path d="M4 6h39M39 2.5 43 6l-4 3.5" />
    </>
  ),
  triangle: (
    <>
      <path d="M4 6h34" />
      <path fill="currentColor" d="M37.5 2.5 44 6l-6.5 3.5z" />
    </>
  ),
  oval: (
    <>
      <path d="M4 6h34" />
      <circle fill="currentColor" cx="41" cy="6" r="3" />
    </>
  ),
  diamond: (
    <>
      <path d="M4 6h30" />
      <path fill="currentColor" d="M34 6l5-3.5 5 3.5-5 3.5z" />
    </>
  ),
  hollowTriangle: (
    <>
      <path d="M4 6h33.5M37.5 2.5 44 6l-6.5 3.5z" />
    </>
  ),
  hollowDiamond: (
    <>
      <path d="M4 6h30M34 6l5-3.5 5 3.5-5 3.5z" />
    </>
  ),
  hollowOval: (
    <>
      <path d="M4 6h34" />
      <circle cx="41" cy="6" r="3" />
    </>
  ),
  bar: (
    <>
      <path d="M4 6h40M44 2v8" />
    </>
  ),
  cross: (
    <>
      <path d="M4 6h36.5M37 2.5l7 7M44 2.5l-7 7" />
    </>
  ),
  one: (
    <>
      <path d="M4 6h40M39 2v8" />
    </>
  ),
  onlyOne: (
    <>
      <path d="M4 6h40M36 2v8M40 2v8" />
    </>
  ),
  many: (
    <>
      <path d="M4 6h40M44 2 36 6l8 4" />
    </>
  ),
  zeroOrOne: (
    <>
      <path d="M4 6h24.5M33.5 6H44M40 2v8" />
      <circle cx="31" cy="6" r="2.5" />
    </>
  ),
  oneOrMany: (
    <>
      <path d="M4 6h40M44 2 36 6l8 4M33 2v8" />
    </>
  ),
  zeroOrMany: (
    <>
      <path d="M4 6h23.5M32.5 6H44M44 2 36 6l8 4" />
      <circle cx="30" cy="6" r="2.5" />
    </>
  ),
}

/** What the choices of a line look like, for its lists: 48 by 12, in the ink of the text beside them. */
const PICTURES = {
  dash: {
    solid: (
      <>
        <path d="M4 6h40" />
      </>
    ),
    dash: (
      <>
        <path strokeDasharray="6 4" strokeLinecap="butt" d="M4 6h40" />
      </>
    ),
    dot: (
      <>
        <path strokeDasharray="0 3.5" d="M4 6h40" />
      </>
    ),
    dashDot: (
      <>
        <path strokeDasharray="6 3 1.5 3" strokeLinecap="butt" d="M4 6h40" />
      </>
    ),
  },
  start: lineEnds,
  end: lineEnds,
  jump: {
    arc: (
      <>
        <path strokeWidth="1" d="M24 1v4M24 10.5v1" />
        <path d="M4 9h15a5 5 0 0 1 10 0h15" />
      </>
    ),
    gap: (
      <>
        <path strokeWidth="1" d="M24 1v10.5" />
        <path d="M4 6h16M28 6h16" />
      </>
    ),
    square: (
      <>
        <path strokeWidth="1" d="M24 1v1.5M24 9v2.5" />
        <path d="M4 9h15V4.5h10V9h15" />
      </>
    ),
    sharp: (
      <>
        <path strokeWidth="1" d="M24 1v2M24 9v2.5" />
        <path d="M4 9h15l5-5.5 5 5.5h15" />
      </>
    ),
  },
} satisfies Record<string, Record<string, ReactNode>>

export type LinePictures = keyof typeof PICTURES

/** The picture of one choice; none for a choice that is told in words */
export function linePicture(set: LinePictures, value: string): ReactNode {
  const drawn = (PICTURES[set] as Record<string, ReactNode>)[value]
  if (!drawn) return undefined
  return (
    <svg
      className="line-picture"
      viewBox="0 0 48 12"
      fill="none"
      stroke="currentColor"
      strokeWidth={1.25}
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden="true"
    >
      {set === 'start' ? <g transform="matrix(-1 0 0 1 48 0)">{drawn}</g> : drawn}
    </svg>
  )
}
