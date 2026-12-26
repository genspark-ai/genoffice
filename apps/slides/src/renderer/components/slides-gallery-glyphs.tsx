import type { CSSProperties } from 'react'
import type { Glyph } from '@genoffice/ui/word-glyph'
import { motionPathTokenRe } from '@genoffice/pptx-engine/anim-presets'
import type { AnimEffectKind, TransitionKind } from '../../shared/ipc'
import { motionPathBox } from '../anim-gallery'

/**
 * The gallery cells of the Transitions and Animations tabs (and two small
 * status-bar / table glyphs), drawn in the visual language of slides-glyphs:
 * 32 units at 32px (16 at 16px), one 1px round-capped line in currentColor,
 * paper fills, colours only through the `wd-f-*` / `wd-s-*` classes.
 *
 * Transitions: the landscape slide with the transition's motif, blue as the
 * accent. Animation effects are drawn wholly in currentColor - the cell's
 * `.rb-anim-entr / -emph / -exit / -media` class supplies PowerPoint's
 * category colour (green / yellow / red / purple) - with a soft wash of the
 * same colour as the fill.
 */

/** the slide: a landscape sheet, 27 x 19, centred on the 32 grid */
const SLIDE = { x: 2.5, y: 6.5, width: 27, height: 19 }
/** text lines and old positions are drawn a step lighter than outlines */
const GREY = { opacity: 0.55 }
const DASH = { strokeDasharray: '2 2' }
const NO_STROKE = { stroke: 'none' }

function Slide({ className = 'wd-f-paper' }: { className?: string }) {
  return <rect className={className} {...SLIDE} />
}
/** the slide's outline alone, redrawn over the fills inside it */
function Frame() {
  return <rect {...SLIDE} />
}

const f2 = (n: number) => Number(n.toFixed(2))

/** an arrowhead at (x, y) pointing along `a` radians */
const head = (x: number, y: number, a: number, len = 3) => {
  const p = (da: number) => `${f2(x - Math.cos(a + da) * len)} ${f2(y - Math.sin(a + da) * len)}`
  return `M${p(Math.PI / 4)}L${x} ${y}L${p(-Math.PI / 4)}`
}
/** a short arrow along a line, its head at (x2, y2) */
const arrow = (x1: number, y1: number, x2: number, y2: number, len = 3) =>
  `M${x1} ${y1}L${x2} ${y2}${head(x2, y2, Math.atan2(y2 - y1, x2 - x1), len)}`

/** an arc of radius r round (cx, cy) from angle a0 to a1 (degrees, clockwise), headed at a1 */
const arcArrow = (cx: number, cy: number, r: number, a0: number, a1: number, len = 3) => {
  const rad = (d: number) => (d * Math.PI) / 180
  const pt = (d: number) => [f2(cx + Math.cos(rad(d)) * r), f2(cy + Math.sin(rad(d)) * r)] as const
  const [x0, y0] = pt(a0)
  const [x1, y1] = pt(a1)
  const large = Math.abs(a1 - a0) > 180 ? 1 : 0
  const sweep = a1 > a0 ? 1 : 0
  const dir = rad(a1) + (sweep ? Math.PI / 2 : -Math.PI / 2)
  return `M${x0} ${y0}A${r} ${r} 0 ${large} ${sweep} ${x1} ${y1}${head(x1, y1, dir, len)}`
}

/** a four-point sparkle of radius `r` round (cx, cy) */
const sparkle = (cx: number, cy: number, r: number) => {
  const k = r * 0.12
  const s = r - k
  return `M${cx} ${cy - r}c${k} ${s - k} ${k * 2} ${s} ${r} ${r}c${-s} ${k} ${-r + k} ${k * 2} ${-r} ${r}c${-k} ${-s + k} ${-k * 2} ${-s} ${-r} ${-r}c${s} ${-k} ${r - k} ${-k * 2} ${r} ${-r}z`
}

/** a five-point star of outer radius R, inner radius r round (cx, cy) */
const star = (cx: number, cy: number, R: number, r: number) => {
  const pts: string[] = []
  for (let i = 0; i < 10; i++) {
    const a = -Math.PI / 2 + (i * Math.PI) / 5
    const rad = i % 2 ? r : R
    pts.push(`${f2(cx + Math.cos(a) * rad)} ${f2(cy + Math.sin(a) * rad)}`)
  }
  return `M${pts.join('L')}z`
}

/** a flat-topped hexagon of radius r round (cx, cy) */
const hex = (cx: number, cy: number, r: number) => {
  const pts: string[] = []
  for (let i = 0; i < 6; i++) {
    const a = (i * Math.PI) / 3
    pts.push(`${f2(cx + Math.cos(a) * r)} ${f2(cy + Math.sin(a) * r)}`)
  }
  return `M${pts.join('L')}z`
}

// ── Transitions ─────────────────────────────────────────────────────────────

/** the dissolve's scattered pixels: [x, y, blue] */
const DISSOLVE: Array<[number, number, boolean]> = [
  [6, 9, true],
  [11.5, 12, false],
  [17, 8.5, true],
  [23, 11, false],
  [8, 16.5, false],
  [14, 15.5, true],
  [20, 15, false],
  [25.5, 18, true],
  [5, 21.5, true],
  [11, 20.5, false],
  [18, 21, true],
  [23.5, 22.5, false],
]

/** the random bars: [y, height, blue] */
const BARS: Array<[number, number, boolean]> = [
  [8, 1.5, true],
  [10.5, 3, false],
  [15, 1, true],
  [17, 3, false],
  [21.5, 2, true],
]

/** the checkerboard: 5 columns x 3 rows across the slide */
const CHECKER = Array.from({ length: 15 }, (_, i) => [i % 5, Math.floor(i / 5)] as const).filter(
  ([c, r]) => (c + r) % 2 === 0,
)

export const TRANSITION_GLYPHS: Record<TransitionKind, Glyph> = {
  none: {
    box: 32,
    // the bare slide, one light slash across it
    body: () => (
      <>
        <Slide />
        <path style={GREY} d="M7.5 21.5l17-11" />
      </>
    ),
  },
  morph: {
    box: 32,
    // a circle turning into a square across the slide
    body: () => (
      <>
        <Slide />
        <circle className="wd-f-blue-soft wd-s-blue" cx="10" cy="16" r="3.5" />
        <path d={arrow(15, 16, 18.5, 16, 2)} />
        <rect className="wd-f-blue wd-s-blue" x="20.5" y="13" width="6" height="6" />
      </>
    ),
  },
  fade: {
    box: 32,
    // the next slide washing in from the right in three steps
    body: () => (
      <>
        <Slide />
        <g className="wd-f-blue-soft" style={NO_STROKE}>
          <rect style={{ opacity: 0.35 }} x="12" y="7" width="5.5" height="18" />
          <rect style={{ opacity: 0.7 }} x="17.5" y="7" width="5.5" height="18" />
          <rect x="23" y="7" width="6" height="18" />
        </g>
        <path style={GREY} d="M6.5 11.5h4M6.5 14.5h3" />
        <Frame />
      </>
    ),
  },
  push: {
    box: 32,
    // the next slide pushing the current one up and out
    body: () => (
      <>
        <Slide />
        <rect className="wd-f-blue-soft" style={NO_STROKE} x="3" y="16" width="26" height="9" />
        <path style={GREY} d="M6.5 10.5h12M6.5 13h7" />
        <path className="wd-s-blue" d={`M2.5 16h27${arrow(16, 23.5, 16, 18.5, 2.5)}`} />
        <Frame />
      </>
    ),
  },
  wipe: {
    box: 32,
    // a straight edge sweeping across from the left
    body: () => (
      <>
        <Slide />
        <rect className="wd-f-blue-soft" style={NO_STROKE} x="3" y="7" width="12.5" height="18" />
        <path className="wd-s-blue" d={`M15.5 6.5v19${arrow(18.5, 16, 25.5, 16, 2.5)}`} />
        <Frame />
      </>
    ),
  },
  split: {
    box: 32,
    // the slide opening from a centre band out to both sides
    body: () => (
      <>
        <Slide />
        <rect className="wd-f-blue-soft" style={NO_STROKE} x="11.5" y="7" width="9" height="18" />
        <path
          className="wd-s-blue"
          d={`M11.5 6.5v19M20.5 6.5v19${arrow(9, 16, 5.5, 16, 2.5)}${arrow(23, 16, 26.5, 16, 2.5)}`}
        />
        <Frame />
      </>
    ),
  },
  reveal: {
    box: 32,
    // the current slide fading away to the left, the next one under it
    body: () => (
      <>
        <Slide className="wd-f-blue-soft" />
        <rect className="wd-f-paper" style={DASH} x="2.5" y="6.5" width="15" height="19" />
        <path className="wd-s-blue" d={arrow(14, 16, 7, 16, 2.5)} />
      </>
    ),
  },
  cut: {
    box: 32,
    // a hard cut straight through the slide: no motion, just the edge
    body: () => (
      <>
        <Slide />
        <rect className="wd-f-blue-soft" style={NO_STROKE} x="16" y="7" width="13" height="18" />
        <path style={GREY} d="M6.5 11.5h6M6.5 14.5h4" />
        <Frame />
        <path className="wd-s-blue" d="M16 3.5v25" />
      </>
    ),
  },
  randomBars: {
    box: 32,
    // bars of the next slide at random heights
    body: () => (
      <>
        <Slide />
        {BARS.map(([y, h, blue]) => (
          <rect
            key={y}
            className={blue ? 'wd-f-blue' : 'wd-f-blue-soft'}
            style={NO_STROKE}
            x="3"
            y={y}
            width="26"
            height={h}
          />
        ))}
        <Frame />
      </>
    ),
  },
  shape: {
    box: 32,
    // a circle opening out of the slide's centre
    body: () => (
      <>
        <Slide />
        <circle className="wd-f-blue-soft wd-s-blue" cx="16" cy="16" r="6.5" />
        <circle style={GREY} cx="16" cy="16" r="2.5" />
      </>
    ),
  },
  pull: {
    box: 32,
    // the current slide pulled off to the right, the next one under it
    body: () => (
      <>
        <Slide className="wd-f-blue-soft" />
        <rect className="wd-f-paper" x="12.5" y="6.5" width="17" height="19" />
        <path className="wd-s-blue" d={arrow(16.5, 16, 25, 16, 2.5)} />
      </>
    ),
  },
  cover: {
    box: 32,
    // the next slide sliding in over the current one from the right
    body: () => (
      <>
        <Slide />
        <path style={GREY} d="M6.5 11.5h5M6.5 14.5h4" />
        <rect className="wd-f-blue-soft wd-s-blue" x="13.5" y="6.5" width="16" height="19" />
        <path className="wd-s-blue" d={arrow(25, 16, 17.5, 16, 2.5)} />
      </>
    ),
  },
  flash: {
    box: 32,
    // a bright burst in the slide
    body: () => (
      <>
        <Slide />
        <path className="wd-f-blue-soft wd-s-blue" d={sparkle(15.5, 16, 7)} />
        <g className="wd-f-blue-mark wd-s-blue">
          <path d={sparkle(24, 11, 2.5)} />
          <path d={sparkle(8.5, 21.5, 2)} />
        </g>
      </>
    ),
  },

  fallOver: {
    box: 32,
    // the slide tipping over backwards from its bottom edge
    body: () => (
      <>
        <Slide />
        <path className="wd-f-blue-soft wd-s-blue" d="M2.5 25.5l5-9h17l5 9z" />
        <path d={arcArrow(16, 18, 8, -60, -20, 2.5)} />
      </>
    ),
  },
  drape: {
    box: 32,
    // a cloth hanging down over the slide, its hem in waves
    body: () => (
      <>
        <Slide />
        <path
          className="wd-f-blue-soft"
          style={NO_STROKE}
          d="M3 7h26v8c-2.2 2.5-4.3 2.5-6.5 0s-4.3-2.5-6.5 0-4.3 2.5-6.5 0-4.3-2.5-6.5 0z"
        />
        <path
          className="wd-s-blue"
          d="M29.5 15c-2.2 2.5-4.3 2.5-6.5 0s-4.3-2.5-6.5 0-4.3 2.5-6.5 0-4.3-2.5-7 0"
        />
        <path style={GREY} d="M9.5 7v7M16 7v6M22.5 7v7" />
        <Frame />
      </>
    ),
  },
  curtains: {
    box: 32,
    // two curtains drawing back to the sides
    body: () => (
      <>
        <Slide />
        <g className="wd-f-blue-soft wd-s-blue">
          <path d="M2.5 6.5h9c-1.5 6-1.5 12 1 19h-10z" />
          <path d="M29.5 6.5h-9c1.5 6 1.5 12-1 19h10z" />
        </g>
        <path style={GREY} d="M6 7v18M26 7v18" />
        <Frame />
      </>
    ),
  },
  wind: {
    box: 32,
    // gusts blowing across the slide
    body: () => (
      <>
        <Slide />
        <path
          className="wd-s-blue"
          d="M6.5 13.5h12a2.5 2.5 0 1 0-2.5-2.5M6.5 17h15a2.5 2.5 0 1 1-2.5 2.5"
        />
        <path style={GREY} d="M6.5 21.5h7" />
      </>
    ),
  },
  prestige: {
    box: 32,
    // the next slide swinging up into view, leaning back
    body: () => (
      <>
        <Slide />
        <path className="wd-f-blue-soft wd-s-blue" d="M7.5 23.5l3-13h11l3 13z" />
        <path style={GREY} d="M12 14.5h8M11.5 17.5h6" />
      </>
    ),
  },
  fracture: {
    box: 32,
    // the slide cracking into pieces
    body: () => (
      <>
        <Slide />
        <path
          className="wd-s-blue"
          d="M15 6.5l-2 5 4 3-3 4 2 3-1 4M13 11.5l-6 2M17 14.5l7-1.5M14 18.5l-5 3.5M16 21.5l6 1"
        />
      </>
    ),
  },
  crush: {
    box: 32,
    // the slide crumpled into a ball
    body: () => (
      <>
        <rect style={{ ...GREY, ...DASH }} {...SLIDE} />
        <path
          className="wd-f-blue-soft wd-s-blue"
          d="M10 12l5-3.5 6 1.5 2.5 5-2.5 5.5-6 1.5-5-3z"
        />
        <path className="wd-s-blue" d="M15 8.5l1 5 5.5 2M16 13.5l-4.5 3M16 13.5l.5 8.5" />
      </>
    ),
  },
  peelOff: {
    box: 32,
    // the slide's corner peeling back, the next slide under it
    body: () => (
      <>
        <path className="wd-f-paper" style={NO_STROKE} d="M2.5 6.5h27v7l-12 12h-15z" />
        <path className="wd-f-blue-soft" style={NO_STROKE} d="M29.5 13.5v12h-12z" />
        <path style={GREY} d="M29.5 13.5v12h-12" />
        <path d="M17.5 25.5h-15v-19h27v7" />
        <path className="wd-f-paper wd-s-blue" d="M29.5 13.5l-12 12v-12z" />
      </>
    ),
  },
  pageCurl: {
    box: 32,
    // a page turning over from the right, like a book
    body: () => (
      <>
        <Slide />
        <rect className="wd-f-blue-soft" style={NO_STROKE} x="16" y="7" width="13" height="18" />
        <Frame />
        <path
          className="wd-f-paper wd-s-blue"
          d="M16 6.5c3-2.5 6-2.5 9.5 0v19c-3.5-2.5-6.5-2.5-9.5 0z"
        />
        <path style={GREY} d="M18.5 11.5h4.5M18.5 14.5h3.5" />
      </>
    ),
  },
  airplane: {
    box: 32,
    // a paper plane flying off the slide
    body: () => (
      <>
        <Slide />
        <path className="wd-f-blue-soft wd-s-blue" d="M7 17.5l19.5-7.5-5.5 12-4-4.5z" />
        <path className="wd-s-blue" d="M17 17.5l9.5-7.5" />
        <path style={{ ...GREY, ...DASH }} d="M5.5 23c1.5-.5 3-1.5 4.5-3" />
      </>
    ),
  },
  origami: {
    box: 32,
    // the slide folded into a paper figure
    body: () => (
      <>
        <Slide />
        <path className="wd-f-blue-soft wd-s-blue" d="M9.5 22.5l6.5-12 6.5 12z" />
        <path className="wd-s-blue" d="M16 10.5v12M9.5 22.5l6.5-5 6.5 5" />
      </>
    ),
  },
  dissolve: {
    box: 32,
    // the slide breaking into scattered pixels
    body: () => (
      <>
        <Slide />
        {DISSOLVE.map(([x, y, blue]) => (
          <rect
            key={`${x}-${y}`}
            className={blue ? 'wd-f-blue' : 'wd-f-blue-soft'}
            style={NO_STROKE}
            x={x}
            y={y}
            width="2.5"
            height="2.5"
          />
        ))}
      </>
    ),
  },
  checkerboard: {
    box: 32,
    // the next slide arriving square by square
    body: () => (
      <>
        <Slide />
        {CHECKER.map(([c, r]) => (
          <rect
            key={`${c}-${r}`}
            className="wd-f-blue-soft"
            style={NO_STROKE}
            x={2.5 + c * 5.4}
            y={6.5 + (r * 19) / 3}
            width="5.4"
            height={19 / 3}
          />
        ))}
        <Frame />
      </>
    ),
  },
  blinds: {
    box: 32,
    // horizontal slats turning open
    body: () => (
      <>
        <Slide />
        <g className="wd-f-blue-soft" style={NO_STROKE}>
          <rect x="3" y="8.5" width="26" height="2.5" />
          <rect x="3" y="13" width="26" height="2.5" />
          <rect x="3" y="17.5" width="26" height="2.5" />
          <rect x="3" y="22" width="26" height="2.5" />
        </g>
        <path className="wd-s-blue" d="M2.5 8.5h27M2.5 13h27M2.5 17.5h27M2.5 22h27" />
        <Frame />
      </>
    ),
  },
  clock: {
    box: 32,
    // a clock hand sweeping the next slide in
    body: () => (
      <>
        <Slide />
        <circle style={GREY} cx="16" cy="16" r="7.5" />
        <path className="wd-f-blue-soft wd-s-blue" d="M16 16V8.5A7.5 7.5 0 0 1 22.5 19.75z" />
      </>
    ),
  },
  ripple: {
    box: 32,
    // rings spreading from the slide's centre
    body: () => (
      <>
        <Slide />
        <circle className="wd-f-blue-mark" style={NO_STROKE} cx="16" cy="16" r="1.5" />
        <circle className="wd-s-blue" cx="16" cy="16" r="4.5" />
        <circle className="wd-s-blue" style={GREY} cx="16" cy="16" r="7.5" />
      </>
    ),
  },
  honeycomb: {
    box: 32,
    // hexagon cells
    body: () => (
      <>
        <Slide />
        <path d={hex(10, 13, 3.5) + hex(22, 13, 3.5) + hex(10, 19.93, 3.5) + hex(22, 19.93, 3.5)} />
        <path className="wd-f-blue-soft wd-s-blue" d={hex(16, 16.46, 3.5)} />
      </>
    ),
  },
  glitter: {
    box: 32,
    // the slide glittering away in sparkles
    body: () => (
      <>
        <Slide />
        <path className="wd-f-blue-soft wd-s-blue" d={sparkle(17, 18, 4)} />
        <g className="wd-f-blue-mark wd-s-blue">
          <path d={sparkle(9.5, 12, 2.5)} />
          <path d={sparkle(23.5, 11, 2)} />
          <path d={sparkle(9, 21.5, 1.5)} />
        </g>
      </>
    ),
  },
  vortex: {
    box: 32,
    // a spiral drawing the slide in
    body: () => (
      <>
        <Slide />
        <path
          className="wd-s-blue"
          d="M16 16a1.5 1.5 0 0 1 3 0a3 3 0 0 1-6 0a4.5 4.5 0 0 1 9 0a6 6 0 0 1-12 0"
        />
      </>
    ),
  },
  shred: {
    box: 32,
    // the slide cut into strips, every other one dropping
    body: () => (
      <>
        {[0, 1, 2, 3, 4].map((i) => (
          <rect
            key={i}
            className={i % 2 ? 'wd-f-blue-soft wd-s-blue' : 'wd-f-paper'}
            x={2.5 + i * 5.6}
            y={i % 2 ? 9 : 6.5}
            width="4.6"
            height="19"
          />
        ))}
      </>
    ),
  },
  switch: {
    box: 32,
    // two slides trading places
    body: () => (
      <>
        <rect className="wd-f-blue-soft wd-s-blue" x="10.5" y="4.5" width="19" height="13" />
        <rect className="wd-f-paper" x="2.5" y="14.5" width="19" height="13" />
        <path d={arcArrow(26, 24.5, 2.5, 0, 90, 2) + 'M28.5 19.5v5'} />
        <path d={arcArrow(6, 7.5, 2.5, 180, 270, 2) + 'M3.5 12.5v-5'} />
      </>
    ),
  },
  flip: {
    box: 32,
    // the slide turning round its vertical axis
    body: () => (
      <>
        <rect className="wd-f-paper" x="4.5" y="6.5" width="11.5" height="19" />
        <path className="wd-f-blue-soft wd-s-blue" d="M16 6.5l9 3v13l-9 3z" />
        <path style={{ ...GREY, ...DASH }} d="M16 3v26" />
      </>
    ),
  },
  gallery: {
    box: 32,
    // slides passing along a wall, the current one in front
    body: () => (
      <>
        <g className="wd-f-blue-soft wd-s-blue">
          <path d="M2.5 9.5l4 1.5v8l-4 1.5z" />
          <path d="M29.5 9.5l-4 1.5v8l4 1.5z" />
        </g>
        <rect className="wd-f-paper" x="8.5" y="9.5" width="15" height="11" />
        <path style={{ ...GREY, ...DASH }} d="M8.5 23.5h15" />
      </>
    ),
  },
  cube: {
    box: 32,
    // the slide on a cube's face, turning to the next face
    body: () => (
      <>
        <path className="wd-f-paper" d="M4.5 11.5l8-4h14l-8 4z" />
        <path className="wd-f-blue-soft wd-s-blue" d="M18.5 11.5l8-4v14l-8 4z" />
        <rect className="wd-f-paper" x="4.5" y="11.5" width="14" height="14" />
      </>
    ),
  },
  doors: {
    box: 32,
    // two doors swinging open on the next slide
    body: () => (
      <>
        <Slide className="wd-f-blue-soft" />
        <g className="wd-f-paper">
          <path d="M2.5 6.5l8 3v13l-8 3z" />
          <path d="M29.5 6.5l-8 3v13l8 3z" />
        </g>
      </>
    ),
  },
  box: {
    box: 32,
    // two faces of a box, the slide turning onto the next face
    body: () => (
      <>
        <path className="wd-f-paper" d="M3.5 9.5l12 3v13l-12-3z" />
        <path className="wd-f-blue-soft wd-s-blue" d="M15.5 12.5l13-3v13l-13 3z" />
      </>
    ),
  },
  comb: {
    box: 32,
    // strips sliding in from alternate sides
    body: () => (
      <>
        {[0, 1, 2, 3, 4].map((i) => (
          <rect
            key={i}
            className={i % 2 ? 'wd-f-blue-soft wd-s-blue' : 'wd-f-paper'}
            x={i % 2 ? 7.5 : 2.5}
            y={6.5 + i * 3.8}
            width="22"
            height="3.8"
          />
        ))}
      </>
    ),
  },
  zoom: {
    box: 32,
    // the next slide growing out of the centre
    body: () => (
      <>
        <Slide />
        <rect className="wd-f-blue-soft wd-s-blue" x="11.5" y="12.5" width="9" height="7" />
        <path
          className="wd-s-blue"
          d={
            arrow(10, 11, 6, 8.5, 2.5) +
            arrow(22, 11, 26, 8.5, 2.5) +
            arrow(10, 21, 6, 23.5, 2.5) +
            arrow(22, 21, 26, 23.5, 2.5)
          }
        />
      </>
    ),
  },
  random: {
    box: 32,
    // a question mark: any of the transitions
    body: () => (
      <>
        <Slide />
        <path
          className="wd-s-blue"
          style={{ strokeWidth: 1.5 }}
          d="M12.5 12.5a3.5 3.5 0 1 1 5 3.2c-1 .5-1.5 1.2-1.5 2.3v.5"
        />
        <circle className="wd-f-blue-mark" style={NO_STROKE} cx="16" cy="21.5" r="1" />
      </>
    ),
  },

  pan: {
    box: 32,
    // a camera viewfinder moving up the slide
    body: () => (
      <>
        <Slide />
        <path d="M6.5 12.5v-3h3M25.5 12.5v-3h-3M6.5 19.5v3h3M25.5 19.5v3h-3" />
        <path className="wd-s-blue" d={arrow(16, 20.5, 16, 11.5, 2.5)} />
      </>
    ),
  },
  ferrisWheel: {
    box: 32,
    // a wheel carrying slides round
    body: () => (
      <>
        <Slide />
        <path style={GREY} d="M12 25.5l4-10.5 4 10.5" />
        <circle cx="16" cy="15" r="6.5" />
        <path style={GREY} d="M16 8.5v13M9.5 15h13" />
        <g className="wd-f-blue-mark" style={NO_STROKE}>
          <rect x="14.75" y="7.25" width="2.5" height="2.5" />
          <rect x="21.25" y="13.75" width="2.5" height="2.5" />
          <rect x="14.75" y="20.25" width="2.5" height="2.5" />
          <rect x="8.25" y="13.75" width="2.5" height="2.5" />
        </g>
      </>
    ),
  },
  conveyor: {
    box: 32,
    // slides riding a belt
    body: () => (
      <>
        <rect className="wd-f-paper" x="5.5" y="12.5" width="9" height="7" />
        <rect className="wd-f-blue-soft wd-s-blue" x="17.5" y="12.5" width="9" height="7" />
        <rect x="3.5" y="21.5" width="25" height="4" rx="2" />
        <circle style={GREY} cx="5.5" cy="23.5" r="1" />
        <circle style={GREY} cx="26.5" cy="23.5" r="1" />
        <path className="wd-s-blue" d={arrow(13.5, 9, 18.5, 9, 2)} />
      </>
    ),
  },
  rotate: {
    box: 32,
    // the slide turning, an arrow on each side
    body: () => (
      <>
        <rect
          className="wd-f-paper"
          transform="rotate(-12 16 16)"
          x="6.5"
          y="9.5"
          width="19"
          height="13"
        />
        <path className="wd-s-blue" d={arcArrow(16, 16, 12.5, 20, 80, 2.5)} />
        <path className="wd-s-blue" d={arcArrow(16, 16, 12.5, 200, 260, 2.5)} />
      </>
    ),
  },
  window: {
    box: 32,
    // a four-pane window opening on the next slide
    body: () => (
      <>
        <Slide />
        <g className="wd-f-blue-soft" style={NO_STROKE}>
          <rect x="3" y="7" width="13" height="9" />
          <rect x="16" y="16" width="13" height="9" />
        </g>
        <path d="M16 6.5v19M2.5 16h27" />
        <Frame />
      </>
    ),
  },
  orbit: {
    box: 32,
    // a slide in the middle of an orbit
    body: () => (
      <>
        <rect className="wd-f-paper" x="10.5" y="12" width="11" height="8" />
        <ellipse
          className="wd-s-blue"
          transform="rotate(-15 16 16)"
          cx="16"
          cy="16"
          rx="13"
          ry="5.5"
        />
        <circle className="wd-f-blue-mark" style={NO_STROKE} cx="27.5" cy="11.5" r="1.75" />
      </>
    ),
  },
  flyThrough: {
    box: 32,
    // the slide flying out towards the viewer, frame inside frame
    body: () => (
      <>
        <rect className="wd-f-paper" style={{ ...GREY, ...DASH }} {...SLIDE} />
        <path style={GREY} d="M2.5 6.5l6 4M29.5 6.5l-6 4M2.5 25.5l6-4M29.5 25.5l-6-4" />
        <rect x="8.5" y="10.5" width="15" height="11" />
        <rect className="wd-f-blue-soft wd-s-blue" x="12.5" y="13.5" width="7" height="5" />
      </>
    ),
  },
}

// ── Animation effects ───────────────────────────────────────────────────────
// Everything in currentColor: the cell's category class colours the glyph.

/** the soft wash of the category colour */
const SOFT: CSSProperties = { fill: 'currentColor', fillOpacity: 0.25 }
/** a solid mark in the category colour */
const SOLID: CSSProperties = { fill: 'currentColor', stroke: 'none' }
const FAINT: CSSProperties = { opacity: 0.4 }

/** the gallery star, spanning the 32 grid like its neighbours */
const STAR = star(16, 16.5, 13, 5.5)
/** a smaller star for the effects that move or frame it */
const STAR_SMALL = (cx: number, cy: number) => star(cx, cy, 8.5, 3.6)

export const ANIM_STAR_GLYPH: Glyph = {
  box: 32,
  body: () => <path style={SOFT} d={STAR} />,
}

export const ANIM_EFFECT_GLYPHS: Partial<Record<AnimEffectKind, Glyph>> = {
  // entrance
  appear: {
    box: 32,
    // the star showing at once inside a dashed frame
    body: () => (
      <>
        <rect style={DASH} x="3.5" y="5.5" width="25" height="21" />
        <path style={SOFT} d={STAR_SMALL(16, 16.5)} />
      </>
    ),
  },
  fade: {
    box: 32,
    // a faint star becoming a full one
    body: () => (
      <>
        <path style={FAINT} d={star(11, 16.5, 8.5, 3.6)} />
        <path style={SOFT} d={star(21, 16.5, 8.5, 3.6)} />
      </>
    ),
  },
  flyIn: {
    box: 32,
    // the star flying up into place
    body: () => (
      <>
        <path style={SOFT} d={STAR_SMALL(16, 11)} />
        <path d={arrow(16, 29.5, 16, 21.5)} />
      </>
    ),
  },
  wipe: {
    box: 32,
    // revealed from the left behind a straight edge
    body: () => (
      <>
        <rect className="wd-f-paper" x="3.5" y="7.5" width="25" height="17" />
        <rect style={{ ...SOLID, opacity: 0.25 }} x="4" y="8" width="11" height="16" />
        <path d={`M15 7.5v17${arrow(18.5, 16, 25, 16, 2.5)}`} />
      </>
    ),
  },
  wipeDown: {
    box: 32,
    // revealed from the top behind a straight edge
    body: () => (
      <>
        <rect className="wd-f-paper" x="3.5" y="5.5" width="25" height="21" />
        <rect style={{ ...SOLID, opacity: 0.25 }} x="4" y="6" width="24" height="7.5" />
        <path d={`M3.5 13.5h25${arrow(16, 16.5, 16, 23.5, 2.5)}`} />
      </>
    ),
  },
  splitIn: {
    box: 32,
    // closing in from both sides to the centre
    body: () => (
      <>
        <rect className="wd-f-paper" x="3.5" y="7.5" width="25" height="17" />
        <path style={FAINT} d="M16 10v12" />
        <path d={arrow(6.5, 16, 13, 16, 2.5) + arrow(25.5, 16, 19, 16, 2.5)} />
      </>
    ),
  },
  bounce: {
    box: 32,
    // a ball bouncing in, its hops shrinking
    body: () => (
      <>
        <path style={FAINT} d="M2.5 28.5h27" />
        <path d="M3.5 27.5c3-17 7-17 10 0c2-9 5-9 7 0" />
        <circle style={SOLID} cx="25" cy="25.5" r="2.5" />
      </>
    ),
  },
  flipIn: {
    box: 32,
    // a panel turning to face front
    body: () => (
      <>
        <rect className="wd-f-paper" x="4.5" y="8.5" width="10" height="15" />
        <path style={SOFT} d="M18.5 5.5l9 3.5v14l-9 3.5z" />
      </>
    ),
  },
  zoom: {
    box: 32,
    // growing out of the centre
    body: () => (
      <>
        <rect style={SOFT} x="12" y="12" width="8" height="8" />
        <path d={arrow(10, 10, 4.5, 4.5) + arrow(22, 22, 27.5, 27.5)} />
      </>
    ),
  },
  // emphasis
  pulse: {
    box: 32,
    // rings beating out from a dot
    body: () => (
      <>
        <circle style={SOLID} cx="16" cy="16" r="3" />
        <circle style={{ opacity: 0.7 }} cx="16" cy="16" r="7.5" />
        <circle style={FAINT} cx="16" cy="16" r="12" />
      </>
    ),
  },
  spin: {
    box: 32,
    // the star turning round, a circling arrow
    body: () => (
      <>
        <path style={SOFT} d={star(16, 16.5, 7, 3)} />
        <path d={arcArrow(16, 16, 11.5, -90, 180, 3)} />
      </>
    ),
  },
  grow: {
    box: 32,
    // a square pulled bigger from opposite corners
    body: () => (
      <>
        <rect style={{ ...FAINT, ...DASH }} x="3.5" y="3.5" width="25" height="25" />
        <rect style={SOFT} x="10.5" y="10.5" width="11" height="11" />
        <path d={arrow(22.5, 9.5, 27.5, 4.5, 2.5) + arrow(9.5, 22.5, 4.5, 27.5, 2.5)} />
      </>
    ),
  },
  teeter: {
    box: 32,
    // a tilted block rocking from side to side
    body: () => (
      <>
        <rect style={SOFT} transform="rotate(-8 16 19)" x="6" y="13.5" width="20" height="11" />
        <path d={arcArrow(16, 14, 11, 220, 320, 2.5)} />
      </>
    ),
  },
  // exit
  disappear: {
    box: 32,
    // the frame left empty, the star gone
    body: () => (
      <>
        <rect style={DASH} x="3.5" y="5.5" width="25" height="21" />
        <path style={{ ...FAINT, ...DASH }} d={STAR_SMALL(16, 16.5)} />
      </>
    ),
  },
  fadeOut: {
    box: 32,
    // a full star turning faint
    body: () => (
      <>
        <path style={SOFT} d={star(11, 16.5, 8.5, 3.6)} />
        <path style={FAINT} d={star(21, 16.5, 8.5, 3.6)} />
      </>
    ),
  },
  flyOut: {
    box: 32,
    // the star flying away downwards
    body: () => (
      <>
        <path style={SOFT} d={STAR_SMALL(16, 11)} />
        <path d={arrow(16, 21.5, 16, 29.5)} />
      </>
    ),
  },
  wipeOut: {
    box: 32,
    // hidden from the right behind a straight edge
    body: () => (
      <>
        <rect className="wd-f-paper" x="3.5" y="7.5" width="25" height="17" />
        <rect style={{ ...SOLID, opacity: 0.25 }} x="17" y="8" width="11" height="16" />
        <path d={`M17 7.5v17${arrow(13.5, 16, 7, 16, 2.5)}`} />
      </>
    ),
  },
  shrink: {
    box: 32,
    // shrinking and turning away into the centre
    body: () => (
      <>
        <rect style={SOFT} transform="rotate(15 16 16)" x="12.5" y="12.5" width="7" height="7" />
        <path d={arrow(4.5, 4.5, 10, 10) + arrow(27.5, 27.5, 22, 22)} />
      </>
    ),
  },
  zoomOut: {
    box: 32,
    // the frame closing in on its centre
    body: () => (
      <>
        <rect style={DASH} x="3.5" y="3.5" width="25" height="25" />
        <rect style={SOFT} x="13" y="13" width="6" height="6" />
        <path
          d={
            arrow(6.5, 6.5, 11, 11, 2.5) +
            arrow(25.5, 6.5, 21, 11, 2.5) +
            arrow(6.5, 25.5, 11, 21, 2.5) +
            arrow(25.5, 25.5, 21, 21, 2.5)
          }
        />
      </>
    ),
  },
  motionPath: {
    box: 32,
    // a dashed path ending in an arrowhead
    body: () => (
      <>
        <path style={DASH} d="M5.5 25c0-13 21-5 21-14.5" />
        <circle style={{ strokeWidth: 1.8 }} cx="5.5" cy="26.5" r="2" />
        <path style={SOLID} d="M23 10l3.5-6.5L30 10z" />
      </>
    ),
  },
  // media
  mediaPlay: {
    box: 32,
    body: () => (
      <>
        <circle className="wd-f-paper" cx="16" cy="16" r="12.5" />
        <path style={SOLID} d="M12.5 10v12l10-6z" />
      </>
    ),
  },
  mediaPause: {
    box: 32,
    body: () => (
      <>
        <circle className="wd-f-paper" cx="16" cy="16" r="12.5" />
        <rect style={SOLID} x="11" y="10" width="3.5" height="12" />
        <rect style={SOLID} x="17.5" y="10" width="3.5" height="12" />
      </>
    ),
  },
  mediaStop: {
    box: 32,
    body: () => (
      <>
        <circle className="wd-f-paper" cx="16" cy="16" r="12.5" />
        <rect style={SOLID} x="10.5" y="10.5" width="11" height="11" rx="1" />
      </>
    ),
  },
}

/** the gallery glyph of an animation effect: its own drawing, or the star */
export function animEffectGlyph(kind: AnimEffectKind): Glyph {
  return ANIM_EFFECT_GLYPHS[kind] ?? ANIM_STAR_GLYPH
}

// ── Motion paths ────────────────────────────────────────────────────────────

/** the 32-grid square a preset path is fitted into (the ring and head overhang it) */
const PATH_AREA = { x: 5, y: 5, side: 22 }

/**
 * A preset motion path as a 32-grid glyph: the path dashed in ink, fitted to
 * the square and centred, a green start ring and a red arrowhead along its
 * last direction - the pathAnimation glyph's language.
 */
export function motionPathGlyph(path: string): Glyph {
  let g = PATH_GLYPHS.get(path)
  if (!g) {
    g = buildMotionPathGlyph(path)
    PATH_GLYPHS.set(path, g)
  }
  return g
}
const PATH_GLYPHS = new Map<string, Glyph>()

function buildMotionPathGlyph(path: string): Glyph {
  const box = motionPathBox(path)
  const side = Math.max(box.w, box.h, 1e-6)
  const k = PATH_AREA.side / side
  const ox = PATH_AREA.x + (PATH_AREA.side - box.w * k) / 2 - box.x * k
  const oy = PATH_AREA.y + (PATH_AREA.side - box.h * k) / 2 - box.y * k
  const tokens = path.match(motionPathTokenRe('MLCZ')) ?? []
  const out: string[] = []
  let cmd = 'M'
  let nums: number[] = []
  let cx = 0
  let cy = 0
  let sx = 0
  let sy = 0
  // the point the last segment came from (a curve's last control point)
  let px = 0
  let py = 0
  let start: [number, number] | undefined
  const flush = () => {
    const up = cmd.toUpperCase()
    const rel = cmd !== up
    const per = up === 'C' ? 6 : 2
    if (up === 'Z') {
      if (cx !== sx || cy !== sy) {
        px = cx
        py = cy
      }
      cx = sx
      cy = sy
      out.push('Z')
      return
    }
    for (let i = 0; i + per <= nums.length; i += per) {
      const seg: string[] = []
      let lx = cx
      let ly = cy
      for (let j = 0; j < per; j += 2) {
        const x = (rel ? cx : 0) + nums[i + j]!
        const y = (rel ? cy : 0) + nums[i + j + 1]!
        seg.push(`${f2(x * k + ox)} ${f2(y * k + oy)}`)
        if (j === per - 2) {
          px = lx
          py = ly
          cx = x
          cy = y
        } else {
          lx = x
          ly = y
        }
      }
      const letter = up === 'M' && i > 0 ? 'L' : up
      out.push(`${letter}${seg.join(' ')}`)
      if (up === 'M' && i === 0) {
        sx = cx
        sy = cy
        start ??= [cx * k + ox, cy * k + oy]
      }
    }
  }
  for (const t of tokens) {
    if (/^[MLCZ]$/i.test(t)) {
      flush()
      cmd = t
      nums = []
    } else nums.push(Number(t))
  }
  flush()
  const d = out.join('')
  const [x0, y0] = start ?? [16, 16]
  const ex = cx * k + ox
  const ey = cy * k + oy
  const a = Math.atan2(cy - py, cx - px)
  // the head: a filled triangle 3.5 long, its tip a little past the end
  const tip = (r: number, da: number) =>
    `${f2(ex + Math.cos(a + da) * r)} ${f2(ey + Math.sin(a + da) * r)}`
  const arrowHead = `M${tip(1.5, 0)}L${tip(2.6, Math.PI * 0.78)}L${tip(2.6, -Math.PI * 0.78)}z`
  return {
    box: 32,
    body: () => (
      <>
        <path style={DASH} d={d} />
        <circle className="wd-s-green" style={{ strokeWidth: 1.8 }} cx={f2(x0)} cy={f2(y0)} r="2" />
        <path className="wd-f-red" style={NO_STROKE} d={arrowHead} />
      </>
    ),
  }
}

// ── small glyphs ────────────────────────────────────────────────────────────

export const GALLERY_SMALL_GLYPHS = {
  notes: {
    box: 16,
    // the status bar's Notes toggle: a notes page, a blue heading line over
    // two text lines
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="1.5" width="11" height="13" />
        <path className="wd-s-blue" d="M5 5h6" />
        <path style={GREY} d="M5 8h6M5 11h4" />
      </>
    ),
  },
  noColor: {
    box: 16,
    // "No Color" on a swatch: one red slash corner to corner (the swatch
    // button is the paper square)
    body: () => <path className="wd-s-red" d="M3.5 12.5l9-9" />,
  },
} satisfies Record<string, Glyph>
