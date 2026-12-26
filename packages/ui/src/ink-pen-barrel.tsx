export type InkPenGlyphKind = 'pen' | 'pencil' | 'highlighter'

/* The Draw tab's pens, by the rules of the glyphs beside them (`drawPen`,
 * `drawEraser`): a 1px line in the ribbon's ink, a
 * flat paper fill, no shading. The pen's own ink (`--ink-pen-color`, document
 * data set by the slot) is one solid area at the writing end:
 *   pen:         the whole curved cone
 *   pencil:      the lead alone, under bare wood and a scalloped cut
 *   highlighter: the chisel */
interface Pen {
  body: string
  ink: string
  /** the pencil's sharpened cone */
  wood?: string
  /** the pencil's facet edges, a softer line */
  facets?: string
}

/** Shown at 1.18 through the viewBox, in a 26 x 56 box: the tray's inner
 *  height. The pens hang from its top edge; the bodies start above it, so the
 *  armed pen can slide down (ink-pens.css). */
const TRAY: Record<InkPenGlyphKind, Pen> = {
  pen: {
    body: 'M8 -8V28H18V-8',
    ink: 'M8 28H18C17.6 33.5 15.4 38 14.4 43L13.6 46.8Q13 48.6 12.4 46.8L11.6 43C10.6 38 8.4 33.5 8 28Z',
  },
  pencil: {
    body: 'M8 -8V28Q9.65 30.6 11.3 28Q13 30.6 14.7 28Q16.35 30.6 18 28V-8',
    facets: 'M11.3 -8V28M14.7 -8V28',
    wood: 'M8 28L12.3 46.4Q13 48.2 13.7 46.4L18 28Z',
    ink: 'M10.6 39Q13 40.8 15.4 39L13.7 46.4Q13 48.2 12.3 46.4Z',
  },
  highlighter: {
    body: 'M5 -8V25C5 30 8.5 30.5 8.5 35V38H17.5V35C17.5 30.5 21 30 21 25V-8',
    ink: 'M9.5 38H16.5V43.6Q16.5 44.4 15.8 44.8L10.7 47.4Q9.5 48 9.5 46.6Z',
  },
}

/** about the origin; the menu turns them 45 degrees, like the Draw button's pen */
const MENU: Record<InkPenGlyphKind, Pen> = {
  pen: {
    body: 'M-2.5 3V-7.5a2.5 2.5 0 0 1 5 0V3Z',
    ink: 'M-2.5 3H2.5C2.4 6 1 8 0 11C-1 8 -2.4 6 -2.5 3Z',
  },
  pencil: {
    body: 'M-2.5 3V-9a1 1 0 0 1 1-1h3a1 1 0 0 1 1 1V3Q1.25 4.6 0 3Q-1.25 4.6 -2.5 3Z',
    facets: 'M0 -9.5V3',
    wood: 'M-2.5 3L0 11L2.5 3Z',
    ink: 'M-1.25 7H1.25L0 11Z',
  },
  highlighter: {
    body: 'M-3.5 -7a2 2 0 0 1 2-2h3a2 2 0 0 1 2 2V2L2 5H-2L-3.5 2Z',
    ink: 'M-2 5H2V8L-2 10.5Z',
  },
}

const PAPER = { fill: 'var(--wd-ico-paper)' }
const WOOD = { fill: 'var(--ink-pen-wood)' }
const INK = { fill: 'var(--ink-pen-color, none)' }
const HAIR = { vectorEffect: 'non-scaling-stroke' } as const

function PenPaths({ pen }: { pen: Pen }) {
  return (
    <>
      {pen.wood && <path d={pen.wood} style={WOOD} {...HAIR} />}
      <path d={pen.body} style={PAPER} {...HAIR} />
      {pen.facets && <path d={pen.facets} strokeOpacity={0.3} {...HAIR} />}
      <path d={pen.ink} style={INK} strokeWidth={0.75} {...HAIR} />
    </>
  )
}

const SVG = {
  fill: 'none',
  stroke: 'currentColor',
  strokeWidth: 1,
  strokeLinecap: 'round',
  strokeLinejoin: 'round',
  'aria-hidden': true,
} as const

/** A tray pen (Docs / Slides ribbon ▸ Draw ▸ Pens). The compact ribbon shrinks it
 *  through CSS: the viewBox scales, the line stays 1px. */
export function InkPenBarrel({ kind }: { kind: InkPenGlyphKind }) {
  return (
    <svg className="ink-pen-barrel" width={26} height={56} viewBox="2 4.6 22 47.4" {...SVG}>
      <g>
        <PenPaths pen={TRAY[kind]} />
      </g>
    </svg>
  )
}

/** A pen of the Add menu (Docs / Slides ribbon ▸ Draw ▸ Add), in the ink it starts with */
export function InkPenMenuIcon({ kind }: { kind: InkPenGlyphKind }) {
  return (
    <svg className="ink-pen-menu-icon" width={20} height={20} viewBox="-10 -10 20 20" {...SVG}>
      <g transform="rotate(45)">
        <PenPaths pen={MENU[kind]} />
      </g>
    </svg>
  )
}
