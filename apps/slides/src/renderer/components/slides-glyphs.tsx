import type { Glyph } from '@genoffice/ui/word-glyph'

/**
 * PowerPoint for Mac's ribbon glyphs that the Fluent set has no icon of the
 * same meaning for (slide show, transitions / animations, views, masters...).
 * Drawn in the visual language of @genoffice/ui's office glyphs: 16 units at
 * 16px or 32 units at 32px, one 1px round-capped line in currentColor, paper
 * fills, blue accent marks, corner marks as `badge` + `knock`. Colours come
 * only from the `wd-f-*` / `wd-s-*` classes (@genoffice/ui/word-glyph.css).
 */

/** the slide: a landscape sheet, 27 x 19, centred on the 32 grid */
const SLIDE = { x: 2.5, y: 6.5, width: 27, height: 19 }
/** the same slide at 16 */
const SLIDE16 = { x: 1.5, y: 3.5, width: 13, height: 9 }
/** text lines are drawn a step lighter than outlines */
const GREY = { opacity: 0.55 }
/** badge strokes share the New Comment + weight */
const MARK = { strokeWidth: 1.8 }

/** the clearance round a stroked mark: the same path, 2 units wider each side */
function Clear({ d, w = 1.8, solid }: { d: string; w?: number; solid?: boolean }) {
  return <path style={{ fill: solid ? undefined : 'none', strokeWidth: w + 4 }} d={d} />
}

function Slide() {
  return <rect className="wd-f-paper" {...SLIDE} />
}

/** the slide carrying a title line and one short text line */
function TextSlide() {
  return (
    <>
      <Slide />
      <path d="M6.5 11.5h12" />
      <path style={GREY} d="M6.5 15.5h8" />
    </>
  )
}

function Slide16() {
  return <rect className="wd-f-paper" {...SLIDE16} />
}

/** a portrait page without the dog-ear (notes / handout pages) */
function Portrait() {
  return <rect className="wd-f-paper" x="6.5" y="2.5" width="19" height="27" />
}

/** "from the beginning": a solid blue start bar */
const START_BAR = { x: 9.5, y: 11.5, width: 2, height: 10 }
const PLAY_AFTER_BAR = 'M14.5 11.5v10l8-5z'
const PLAY_CENTRED = 'M12.5 11.5v10l8-5z'

/** a four-point sparkle of radius `r` round (cx, cy) */
const sparkle = (cx: number, cy: number, r: number) => {
  const k = r * 0.12
  const s = r - k
  return `M${cx} ${cy - r}c${k} ${s - k} ${k * 2} ${s} ${r} ${r}c${-s} ${k} ${-r + k} ${k * 2} ${-r} ${r}c${-k} ${-s + k} ${-k * 2} ${-s} ${-r} ${-r}c${s} ${-k} ${r - k} ${-k * 2} ${r} ${-r}z`
}

/** a mouse pointer, its tip at (x, y); `s` scales it (1: the 12.5-unit badge pointer) */
const pointer = (x: number, y: number, s = 1) => {
  const n = (v: number) => +(v * s).toFixed(2)
  return `M${x} ${y}v${n(12.5)}l${n(3.2)} ${n(-3)} ${n(2.6)} ${n(5.2)} ${n(2.2)} ${n(-1.1)} ${n(-2.6)} ${n(-5.1)}h${n(4.4)}z`
}

/** a microphone over the slide's lower-right corner */
const MIC_HEAD = { x: 21.5, y: 13.5, width: 6, height: 10, rx: 3 }
const MIC_YOKE = 'M18.5 20.5a6 6 0 0 0 12 0M24.5 26.5v3M21.5 29.5h6'
/** a gear outline round (cx, cy): `n` square teeth on a ring of radius r */
const gear = (cx: number, cy: number, r: number, tooth: number, n: number) => {
  const pts: string[] = []
  const step = (Math.PI * 2) / n
  const half = step / 4
  for (let i = 0; i < n; i++) {
    const a = i * step - Math.PI / 2
    const p = (ang: number, rad: number) =>
      `${(cx + Math.cos(ang) * rad).toFixed(2)} ${(cy + Math.sin(ang) * rad).toFixed(2)}`
    pts.push(p(a - half * 2, r), p(a - half, r), p(a - half * 0.7, r + tooth))
    pts.push(p(a + half * 0.7, r + tooth), p(a + half, r))
  }
  return `M${pts.join('L')}z`
}
const GEAR = gear(24, 24, 4.6, 2, 8)
/** a check over the lower-right corner */
const CHECK_MARK = 'M19.5 24.5l3.5 3.5 6.5-7'
/** the hide slash, edge to edge across the slide */
const HIDE_SLASH = 'M6.5 29l19-26'
/** the same reset arrow at 32, round (24, 24) */
const RESET_ARC32 = 'M29 24a5 5 0 1 1-1.5-3.6'
const RESET_HEAD32 = 'M27.8 17.2v3.4h-3.4'

/** a picture: the frame, a paper sky, a mountain and a sun (as Insert ▸ Picture) */
function Picture({
  x = 2.5,
  y = 5.5,
  w = 27,
  h = 21,
}: {
  x?: number
  y?: number
  w?: number
  h?: number
}) {
  const b = y + h
  // the mountain: rises from the left foot to a peak at 1/3 width, dips and
  // rises again before running down to the right edge
  const ridge = `M${x} ${b - h * 0.24}l${w * 0.26} ${-h * 0.33} ${w * 0.26} ${h * 0.33} ${w * 0.15} ${-h * 0.19} ${w * 0.33} ${h * 0.43}`
  return (
    <>
      <rect className="wd-f-paper" x={x} y={y} width={w} height={h} />
      <path className="wd-f-blue-light" style={{ stroke: 'none' }} d={`${ridge}H${x}z`} />
      <path className="wd-s-blue-fill" d={ridge} />
      <circle
        className="wd-f-orange-mark"
        style={{ stroke: 'none' }}
        cx={x + w * 0.72}
        cy={y + h * 0.26}
        r={Math.min(w, h) * 0.12}
      />
      <rect x={x} y={y} width={w} height={h} />
    </>
  )
}

/** a short arrow along a line, its head at (x2, y2) */
const arrow = (x1: number, y1: number, x2: number, y2: number, head = 3) => {
  const a = Math.atan2(y2 - y1, x2 - x1)
  const p = (da: number) =>
    `${(x2 - Math.cos(a + da) * head).toFixed(2)} ${(y2 - Math.sin(a + da) * head).toFixed(2)}`
  return `M${x1} ${y1}L${x2} ${y2}M${p(Math.PI / 4)}L${x2} ${y2}L${p(-Math.PI / 4)}`
}

/** the green + over the upper-left corner (as View ▸ New Window / New Comment) */
const PLUS_MARK = 'M8 1.5v11M2.5 7h11'
/** the green + over the lower-right corner */
const PLUS_LR = 'M24.5 19v10M19.5 24h10'
/** the red × over the lower-right corner (as Review ▸ Reject) */
const DELETE_LR = 'M20.5 20.5l9 9M29.5 20.5l-9 9'

/**
 * The suite's pencil (as Review ▸ Track Changes), built upright round (0,0)
 * and turned 45° so it lies tip down-left: a square end with one band, a
 * straight body, a short cone and a small solid lead.
 */
type PencilAt = { cx: number; cy: number; end: number; body: number; tip: number }
const pencilOutline = (end: number, body: number, tip: number) =>
  `M-2 ${-end}h4v${end + body}l-2 ${tip}-2 ${-tip}z`
function Pencil({ cx, cy, end, body, tip }: PencilAt) {
  return (
    <g transform={`translate(${cx} ${cy}) rotate(45)`}>
      <path className="wd-f-paper wd-s-blue" d={pencilOutline(end, body, tip)} />
      <path className="wd-s-blue" d={`M-2 ${2.5 - end}h4M-2 ${body}h4`} />
      <path
        className="wd-f-blue-mark"
        style={{ stroke: 'none' }}
        d={`M-.9 ${body + tip - 2}h1.8L0 ${body + tip}z`}
      />
    </g>
  )
}
function PencilClear({ cx, cy, end, body, tip }: PencilAt) {
  return (
    <g transform={`translate(${cx} ${cy}) rotate(45)`}>
      <Clear solid w={1} d={pencilOutline(end, body, tip)} />
    </g>
  )
}
const EDIT_PENCIL: PencilAt = { cx: 24, cy: 22, end: 7, body: 6, tip: 4 }

/** a table block: the outline with `rows` x `cols` even cells */
function Grid({
  x,
  y,
  w,
  h,
  rows,
  cols,
  fill = 'wd-f-paper',
  blue,
}: {
  x: number
  y: number
  w: number
  h: number
  rows: number
  cols: number
  fill?: string
  blue?: boolean
}) {
  let d = ''
  for (let r = 1; r < rows; r++) d += `M${x} ${y + (h / rows) * r}h${w}`
  for (let c = 1; c < cols; c++) d += `M${x + (w / cols) * c} ${y}v${h}`
  const ink = blue ? 'wd-s-blue' : undefined
  return (
    <>
      <rect className={blue ? `${fill} wd-s-blue` : fill} x={x} y={y} width={w} height={h} />
      {d && <path className={ink} d={d} />}
    </>
  )
}

/** the Draw pen (as Draw ▸ Pen), lying tip down-left, its ink stroke beside it */
function InkPen() {
  return (
    <>
      <path className="wd-s-red" d="M3.5 26.5c2-3 3.5-3 5 0s3 3 5 0" />
      <g transform="translate(17.5 17.5) rotate(45)">
        <path className="wd-f-paper" d="M-2.5 -13a2.5 2.5 0 0 1 5 0v13h-5z" />
        <path d="M-2.5 -4.5h5" />
        <path className="wd-f-paper" d="M-2.5 0 0 5.5 2.5 0z" />
        <path className="wd-f-red" style={{ stroke: 'none' }} d="M-1.1 3.1h2.2L0 5.5z" />
      </g>
    </>
  )
}
/** the hide slash for a diagonal pen: across it, upper left to lower right */
const INK_SLASH = 'M4.5 4.5l23 23'

/** the motion path: a dashed S from a green start ring to a red arrowhead */
const PATH32 = 'M5.5 24c0-13 21-5 21-14.5'

/** a five-point star of outer radius R, inner radius r round (cx, cy) */
const star = (cx: number, cy: number, R: number, r: number) => {
  const pts: string[] = []
  for (let i = 0; i < 10; i++) {
    const a = -Math.PI / 2 + (i * Math.PI) / 5
    const rad = i % 2 ? r : R
    pts.push(`${(cx + Math.cos(a) * rad).toFixed(2)} ${(cy + Math.sin(a) * rad).toFixed(2)}`)
  }
  return `M${pts.join('L')}z`
}
/** the animation effect star, spanning the 32 grid like its neighbours */
const STAR = star(15, 15.5, 13, 5.5)

/** the play disc badge over the lower-right corner */
function PlayDisc() {
  return (
    <>
      <circle className="wd-f-paper wd-s-blue" cx="24" cy="24" r="5.5" />
      <path className="wd-f-blue-mark wd-s-blue" d="M22.5 21.5v5l4-2.5z" />
    </>
  )
}
function PlayDiscClear() {
  return <circle cx="24" cy="24" r="7.5" />
}

/** a projection screen: the roller bar, the screen, its pole and foot */
function ScreenOnStand() {
  return (
    <>
      <rect className="wd-f-paper" x="4.5" y="5.5" width="21" height="14" />
      <path d="M2.5 5.5h25M15 19.5v7M10.5 26.5h9" />
    </>
  )
}

/** the record button over the screen's lower-right corner: a ring, a red dot */
function RecordButton() {
  return (
    <>
      <circle className="wd-f-paper" cx="24.5" cy="20.5" r="5.5" />
      <circle className="wd-f-red" style={{ stroke: 'none' }} cx="24.5" cy="20.5" r="3" />
    </>
  )
}
function RecordButtonClear() {
  return <circle cx="24.5" cy="20.5" r="7.5" />
}

/**
 * The 3D model cube on the 32 grid: a 16-unit front face (x 4.5-20.5,
 * y 11.5-27.5) and a 7-unit depth up and to the right, so the top and right
 * faces show. `mirror` flips it so the left face shows instead. `lit` fills
 * the face turned to the camera in blue; the hidden back / bottom faces are
 * drawn dashed in soft blue under a see-through (wireframe) cube.
 */
type CubeFace = 'front' | 'top' | 'side' | 'back' | 'bottom'
const CUBE: Record<CubeFace, string> = {
  front: 'M4.5 11.5h16v16h-16z',
  top: 'M4.5 11.5l7-7h16l-7 7z',
  side: 'M20.5 11.5l7-7v16l-7 7z',
  back: 'M11.5 4.5h16v16h-16z',
  bottom: 'M4.5 27.5l7-7h16l-7 7z',
}
function Cube({
  lit = [],
  soft = [],
  hidden,
  mirror,
}: {
  lit?: CubeFace[]
  soft?: CubeFace[]
  hidden?: 'back' | 'bottom'
  mirror?: boolean
}) {
  const fill = (f: CubeFace, base: string) =>
    lit.includes(f) ? 'wd-f-blue' : soft.includes(f) ? 'wd-f-blue-soft' : hidden ? undefined : base
  return (
    <g transform={mirror ? 'matrix(-1 0 0 1 32 0)' : undefined}>
      {hidden && (
        <path className="wd-f-blue-soft" style={{ strokeDasharray: '2 1.5' }} d={CUBE[hidden]} />
      )}
      {hidden && (
        <path style={{ ...GREY, strokeDasharray: '2 1.5' }} d="M11.5 4.5v16h16M11.5 20.5l-7 7" />
      )}
      <path className={fill('top', 'wd-f-paper')} d={CUBE.top} />
      <path className={fill('side', 'wd-f-shade')} d={CUBE.side} />
      <path className={fill('front', 'wd-f-paper')} d={CUBE.front} />
    </g>
  )
}

export const SLIDES_GLYPHS = {
  // ---- Slide Show ▸ Start Slide Show ----
  playFromStart: {
    box: 32,
    body: () => (
      <>
        <Slide />
        <rect className="wd-f-blue" style={{ stroke: 'none' }} {...START_BAR} />
        <path className="wd-f-blue wd-s-blue" d={PLAY_AFTER_BAR} />
      </>
    ),
  },
  playFromCurrent: {
    box: 32,
    body: () => (
      <>
        <Slide />
        <path className="wd-f-blue wd-s-blue" d={PLAY_CENTRED} />
      </>
    ),
  },
  playFromStart16: {
    box: 16,
    body: () => (
      <>
        <Slide16 />
        <rect
          className="wd-f-blue"
          style={{ stroke: 'none' }}
          x="4"
          y="5.5"
          width="1.5"
          height="5"
        />
        <path className="wd-f-blue wd-s-blue" d="M7.5 5.5v5l4-2.5z" />
      </>
    ),
  },
  playFromCurrent16: {
    box: 16,
    body: () => (
      <>
        <Slide16 />
        <path className="wd-f-blue wd-s-blue" d="M6.5 5.5v5l4-2.5z" />
      </>
    ),
  },
  customShow: {
    box: 32,
    // the slide, a bulleted list card (the show's own slide order) over its
    // lower-right corner
    body: () => <TextSlide />,
    knock: () => <rect x="15.5" y="15.5" width="16" height="16" />,
    badge: () => (
      <>
        <rect className="wd-f-paper" x="17.5" y="17.5" width="12" height="12" />
        <g className="wd-f-blue-mark" style={{ stroke: 'none' }}>
          <rect x="19.5" y="19.5" width="1.5" height="1.5" />
          <rect x="19.5" y="22.75" width="1.5" height="1.5" />
          <rect x="19.5" y="26" width="1.5" height="1.5" />
        </g>
        <path style={GREY} d="M22.5 20.5h5M22.5 23.5h5M22.5 26.5h4" />
      </>
    ),
  },
  // ---- Review ▸ Proofing ----
  spellingAi: {
    box: 32,
    // the suite's Spelling glyph ("abc" over a green check), the check moved
    // left for the AI sparkle at its lower right: here the check is an AI run
    body: () => (
      <>
        <path d="M11 8.5v7M11 12a3 3.5 0 1 1-6 0 3 3.5 0 1 1 6 0M13.5 4v11.5M20 12a3 3.5 0 1 1-6.5 0 3 3.5 0 1 1 6.5 0M27.5 9.6a3 3.5 0 1 0 0 4.8" />
        <path className="wd-s-green" d="M4.5 24l4.5 4.5 9-9" />
        <path className="wd-s-ai" style={{ strokeWidth: 1.5 }} d={sparkle(25, 24.5, 4.5)} />
      </>
    ),
  },
  // ---- Slide Show ▸ Set Up ----
  setUpShow: {
    box: 32,
    body: () => <TextSlide />,
    knock: () => <circle cx="24" cy="24" r="8.6" />,
    badge: () => (
      <>
        <path className="wd-f-paper" d={GEAR} />
        <circle cx="24" cy="24" r="1.8" />
      </>
    ),
  },
  hideSlide: {
    box: 32,
    // the slide crossed by one slash; the slide stops short of it
    body: () => <TextSlide />,
    knock: () => <Clear d={HIDE_SLASH} w={1.5} />,
    badge: () => <path style={{ strokeWidth: 1.5 }} d={HIDE_SLASH} />,
  },
  recordNarration: {
    box: 32,
    // a microphone standing over the slide's lower-right corner
    body: () => <TextSlide />,
    knock: () => (
      <>
        <rect x="19.5" y="11.5" width="10" height="14" rx="5" />
        <Clear w={1} d={MIC_YOKE} />
      </>
    ),
    badge: () => (
      <>
        <rect className="wd-f-paper" {...MIC_HEAD} />
        <path d={MIC_YOKE} />
      </>
    ),
  },
  recordFromStart: {
    box: 32,
    // a projection screen on its stand, a play mark on it, the record button
    // over its lower-right corner
    body: () => (
      <>
        <ScreenOnStand />
        <path className="wd-f-blue wd-s-blue" d="M11.5 9v7l5.5-3.5z" />
      </>
    ),
    knock: () => <RecordButtonClear />,
    badge: () => <RecordButton />,
  },
  recordFromCurrent: {
    box: 32,
    // the same screen showing a slide: a picture block and its text lines
    body: () => (
      <>
        <ScreenOnStand />
        <rect className="wd-f-blue wd-s-blue" x="7.5" y="9.5" width="6" height="5" />
        <path d="M16.5 9.5h6" />
        <path style={GREY} d="M16.5 12.5h4" />
      </>
    ),
    knock: () => <RecordButtonClear />,
    badge: () => <RecordButton />,
  },
  clearRecording: {
    box: 32,
    // a film frame, perforated down both sides, the red x over its
    // lower-right corner
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="5.5" width="27" height="20" />
        <path style={GREY} d="M7.5 5.5v20M24.5 5.5v20" />
        <g style={{ fill: 'currentColor', stroke: 'none' }}>
          {[8, 12.5, 17, 21.5].map((y) => (
            <g key={y}>
              <rect x="4.25" y={y} width="1.5" height="1.5" />
              <rect x="26.25" y={y} width="1.5" height="1.5" />
            </g>
          ))}
        </g>
      </>
    ),
    knock: () => <Clear d={DELETE_LR} />,
    badge: () => <path className="wd-s-red" style={MARK} d={DELETE_LR} />,
  },

  // ---- Transitions / Animations ----
  preview: {
    box: 32,
    // Transitions ▸ Preview: a slide being wiped - the incoming panel (soft
    // blue) slides in along a diagonal edge, a grey trail behind it - and a
    // play disc over its lower-right corner
    body: () => (
      <>
        <Slide />
        <path className="wd-f-blue-soft" style={{ stroke: 'none' }} d="M18 7h11v18H13z" />
        <path className="wd-s-blue" d="M18 7l-5 18" />
        <path style={GREY} d="M12.5 7l-5 18" />
      </>
    ),
    knock: () => <PlayDiscClear />,
    badge: () => <PlayDisc />,
  },
  previewAnimation: {
    box: 32,
    // Animations ▸ Preview: an effect star, a play disc over its lower right
    body: () => <path className="wd-f-blue-soft" d={STAR} />,
    knock: () => <PlayDiscClear />,
    badge: () => <PlayDisc />,
  },
  effectOptionsAnimation: {
    box: 32,
    // Animations ▸ Effect Options: the effect star, a three-slider options
    // badge over its lower right
    body: () => <path className="wd-f-blue-soft" d={STAR} />,
    knock: () => <rect x="16.5" y="17.5" width="15.5" height="14.5" />,
    badge: () => (
      <>
        <path d="M19.5 21.5h10M19.5 25.5h10M19.5 29.5h10" />
        <g className="wd-f-paper wd-s-blue">
          <circle cx="26" cy="21.5" r="1.5" />
          <circle cx="22" cy="25.5" r="1.5" />
          <circle cx="25" cy="29.5" r="1.5" />
        </g>
      </>
    ),
  },
  effectOptions: {
    box: 32,
    // a square sheet, a blue arrow flying up and to the right out of two
    // dotted motion trails
    body: () => (
      <>
        <rect className="wd-f-paper" x="3.5" y="3.5" width="25" height="25" />
        <path className="wd-s-blue" d="M10.5 21.5l11-11M15.5 10.5h6v6" />
        <path
          className="wd-s-blue"
          style={{ strokeDasharray: '1.5 2' }}
          d="M6.5 16.5l5-5M15.5 25.5l5-5"
        />
      </>
    ),
  },
  applyAll: {
    box: 32,
    // three slides fanned back, a blue check over the front one's corner
    body: () => (
      <>
        <path className="wd-f-paper" style={{ stroke: 'none' }} d="M8.5 8.5v-3h20v14h-3v-11z" />
        <path d="M8.5 8.5v-3h20v14h-3" />
        <path className="wd-f-paper" style={{ stroke: 'none' }} d="M5.5 11.5v-3h20v14h-3v-11z" />
        <path d="M5.5 11.5v-3h20v14h-3" />
        <rect className="wd-f-paper" x="2.5" y="11.5" width="20" height="14" />
      </>
    ),
    knock: () => <Clear d={CHECK_MARK} />,
    badge: () => <path className="wd-s-blue" style={MARK} d={CHECK_MARK} />,
  },
  animPane: {
    box: 32,
    // a window, the pane down its right: three rows, each led by a sparkle
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="4.5" width="27" height="23" />
        <rect className="wd-f-shade" style={{ stroke: 'none' }} x="3" y="5" width="26" height="3" />
        <path d="M2.5 8.5h27M14.5 8.5v19" />
        <rect style={GREY} x="5.5" y="12.5" width="6" height="4" />
        <g className="wd-f-blue-mark wd-s-blue">
          <path d={sparkle(18.5, 12.5, 2)} />
          <path d={sparkle(18.5, 18, 2)} />
          <path d={sparkle(18.5, 23.5, 2)} />
        </g>
        <path style={GREY} d="M21.5 12.5h5M21.5 18h5M21.5 23.5h4" />
      </>
    ),
  },
  trigger: {
    box: 32,
    // a lightning bolt, a pointer clicking (click rays) over its lower right
    body: () => <path className="wd-f-orange" d="M15.5 2.5l-9 13h6.5l-3 11 10-14h-6.5l3-10z" />,
    knock: () => (
      <>
        <Clear solid w={1} d={pointer(19.5, 16.5)} />
        <Clear w={1} d="M16.5 13.5l-2-2M19.5 13v-3M22.5 13.5l2-2" />
      </>
    ),
    badge: () => (
      <>
        <path className="wd-f-paper" d={pointer(19.5, 16.5)} />
        <path className="wd-s-blue" d="M16.5 13.5l-2-2M19.5 13v-3M22.5 13.5l2-2" />
      </>
    ),
  },
  animPainter: {
    box: 32,
    // the Format Painter's brush (bristle block, ferrule, handle), a blue
    // sparkle beside its handle
    body: () => (
      <>
        <rect className="wd-f-tan" x="4.5" y="3.5" width="17" height="9" rx="1" />
        <path d="M4.5 12.5h17v3a1.5 1.5 0 0 1-1.5 1.5h-14a1.5 1.5 0 0 1-1.5-1.5zM10.5 17v8.5a2.5 2.5 0 0 0 5 0V17" />
      </>
    ),
    knock: () => <Clear solid w={1} d={sparkle(24.5, 23, 5)} />,
    badge: () => <path className="wd-f-blue wd-s-blue" d={sparkle(24.5, 23, 5)} />,
  },

  // ---- View ▸ Presentation Views ----
  viewNormal: {
    box: 32,
    // a window: a narrow column of three thumbnails, the large slide beside it
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="5.5" width="27" height="21" />
        <path d="M9.5 5.5v21" />
        <rect className="wd-s-blue" x="4.5" y="8.5" width="3" height="3" />
        <rect x="4.5" y="14.5" width="3" height="3" />
        <rect x="4.5" y="20.5" width="3" height="3" />
        <rect x="12.5" y="8.5" width="14" height="10" />
        <path style={GREY} d="M12.5 22.5h14" />
      </>
    ),
  },
  viewSorter: {
    box: 32,
    // six slides in two rows of three
    body: () => (
      <>
        <g className="wd-f-paper">
          <rect className="wd-s-blue" x="2.5" y="7.5" width="7" height="6" />
          <rect x="12.5" y="7.5" width="7" height="6" />
          <rect x="22.5" y="7.5" width="7" height="6" />
          <rect x="2.5" y="18.5" width="7" height="6" />
          <rect x="12.5" y="18.5" width="7" height="6" />
          <rect x="22.5" y="18.5" width="7" height="6" />
        </g>
      </>
    ),
  },
  viewNotesPage: {
    box: 32,
    // a portrait page, the slide at its head, the notes under it
    body: () => (
      <>
        <Portrait />
        <rect x="9.5" y="5.5" width="13" height="9" />
        <path style={GREY} d="M9.5 18.5h13M9.5 21.5h13M9.5 24.5h9" />
      </>
    ),
  },
  // ---- View ▸ Master Views ----
  slideMaster: {
    box: 32,
    // the master thumbnail (blue) with one layout under it, the large slide
    // beside them
    body: () => (
      <>
        <rect className="wd-f-blue-soft wd-s-blue" x="2.5" y="8.5" width="7" height="5" />
        <path d="M5.5 13.5v4" />
        <rect className="wd-f-paper" x="2.5" y="17.5" width="7" height="5" />
        <rect className="wd-f-paper" x="12.5" y="8.5" width="17" height="14" />
        <path className="wd-s-blue" d="M15.5 12.5h11" />
        <path style={GREY} d="M15.5 16.5h11M15.5 19.5h7" />
      </>
    ),
  },
  handoutMaster: {
    box: 32,
    // a portrait page holding six slides, two across and three down
    body: () => (
      <>
        <Portrait />
        <rect x="9.5" y="5.5" width="5" height="5" />
        <rect x="17.5" y="5.5" width="5" height="5" />
        <rect x="9.5" y="13.5" width="5" height="5" />
        <rect x="17.5" y="13.5" width="5" height="5" />
        <rect x="9.5" y="21.5" width="5" height="5" />
        <rect x="17.5" y="21.5" width="5" height="5" />
      </>
    ),
  },
  notesMaster: {
    box: 32,
    // the notes page, its slide held in a blue dashed master frame
    body: () => (
      <>
        <Portrait />
        <rect
          className="wd-s-blue"
          style={{ strokeDasharray: '1.5 1.5' }}
          x="8.5"
          y="4.5"
          width="15"
          height="11"
        />
        <rect x="10.5" y="6.5" width="11" height="7" />
        <path style={GREY} d="M9.5 19.5h13M9.5 22.5h13M9.5 25.5h9" />
      </>
    ),
  },
  // ---- View ▸ Zoom ----
  fitWindow: {
    box: 32,
    // a small slide in a frame, four blue arrows pushing out to its corners
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="4.5" width="27" height="23" />
        <rect x="10.5" y="12.5" width="11" height="7" />
        <path
          className="wd-s-blue"
          d="M8.5 10.5l-3-3M5.5 10.5v-3h3M23.5 10.5l3-3M23.5 7.5h3v3M8.5 21.5l-3 3M5.5 21.5v3h3M23.5 21.5l3 3M26.5 21.5v3h-3"
        />
      </>
    ),
  },

  // ---- Design ----
  slideSize: {
    box: 32,
    body: () => (
      <>
        <Slide />
        <path className="wd-s-blue" d="M8.5 21.5l15-11M17.5 10.5h6v5M8.5 15.5v6h6" />
      </>
    ),
  },
  variants: {
    box: 32,
    // three swatch cards fanned from one pivot; the front (blue) card stands
    // over the two behind it, their outlines stopping short of it
    body: () => (
      <>
        <rect
          className="wd-f-orange"
          transform="rotate(-28 16 27)"
          x="12.5"
          y="5.5"
          width="7"
          height="20"
          rx="1"
        />
        <rect
          className="wd-f-pink"
          transform="rotate(28 16 27)"
          x="12.5"
          y="5.5"
          width="7"
          height="20"
          rx="1"
        />
      </>
    ),
    knock: () => <rect style={{ strokeWidth: 4 }} x="12.5" y="4.5" width="7" height="24" rx="1" />,
    badge: () => (
      <>
        <rect className="wd-f-blue" x="12.5" y="4.5" width="7" height="24" rx="1" />
        <circle className="wd-f-paper" cx="16" cy="24.5" r="1.5" />
      </>
    ),
  },

  // ---- Insert ----
  smartArt: {
    box: 32,
    // a small hierarchy: one box over two, joined by an elbow line
    body: () => (
      <>
        <path d="M16.5 10.5v5M8.5 15.5h16M8.5 15.5v6M24.5 15.5v6" />
        <rect className="wd-f-blue wd-s-blue" x="11.5" y="3.5" width="10" height="7" />
        <rect className="wd-f-blue-soft wd-s-blue" x="3.5" y="21.5" width="10" height="7" />
        <rect className="wd-f-paper wd-s-green" x="19.5" y="21.5" width="10" height="7" />
      </>
    ),
  },
  zoomJump: {
    box: 32,
    // the slide, a blue magnifier over its lower-right corner
    body: () => <TextSlide />,
    knock: () => (
      <>
        <circle cx="21.5" cy="20" r="8" />
        <Clear w={2.2} d="M26 24.5l3.5 3.5" />
      </>
    ),
    badge: () => (
      <g className="wd-s-blue">
        <circle className="wd-f-paper" cx="21.5" cy="20" r="6" />
        <path style={{ strokeWidth: 2.2 }} d="M26 24.5l3.5 3.5" />
      </g>
    ),
  },
  action: {
    box: 32,
    // a round action button, a pointer pressing it from the lower right
    body: () => (
      <>
        <circle className="wd-f-blue-soft wd-s-blue" cx="13" cy="13" r="10" />
        <circle className="wd-f-blue wd-s-blue" cx="13" cy="13" r="4" />
      </>
    ),
    knock: () => <Clear solid w={1} d={pointer(17.5, 17.5)} />,
    badge: () => <path className="wd-f-paper" d={pointer(17.5, 17.5)} />,
  },
  screenshot: {
    box: 32,
    // a dashed capture rectangle being dragged out by a blue crosshair just
    // past its lower-right corner (open centre)
    body: () => (
      <>
        <rect
          className="wd-f-paper"
          style={{ strokeDasharray: '2 2' }}
          x="2.5"
          y="4.5"
          width="21"
          height="17"
        />
        <path className="wd-s-blue" d="M25.5 18.5v4M25.5 26.5v4M19.5 24.5h4M27.5 24.5h3" />
      </>
    ),
  },
  screenRecording: {
    box: 32,
    // a monitor on its stand, a red record dot over the screen's corner
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="4.5" width="27" height="19" />
        <rect style={GREY} x="4.5" y="6.5" width="23" height="15" />
        <path d="M14.5 23.5v4M18.5 23.5v4M10.5 27.5h12" />
      </>
    ),
    knock: () => <circle cx="24.5" cy="18.5" r="7" />,
    badge: () => (
      <circle className="wd-f-red" style={{ stroke: 'none' }} cx="24.5" cy="18.5" r="4.5" />
    ),
  },

  // ---- Home ▸ Drawing ----
  arrange: {
    box: 32,
    // a shaded square sent behind a paper circle
    body: () => <rect className="wd-f-shade" x="3.5" y="3.5" width="16" height="16" />,
    knock: () => <circle cx="20" cy="20" r="10.5" />,
    badge: () => <circle className="wd-f-paper" cx="20" cy="20" r="8.5" />,
  },
  quickStyles: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-blue-soft wd-s-blue" x="3.5" y="4.5" width="25" height="15" rx="3" />
        <circle className="wd-f-blue" style={{ stroke: 'none' }} cx="9" cy="25.5" r="2.5" />
        <circle className="wd-f-orange-mark" style={{ stroke: 'none' }} cx="16" cy="25.5" r="2.5" />
        <circle className="wd-f-pink" style={{ stroke: 'none' }} cx="23" cy="25.5" r="2.5" />
      </>
    ),
  },
  quickStyles16: {
    box: 16,
    body: () => (
      <>
        <rect className="wd-f-blue-soft wd-s-blue" x="1.5" y="1.5" width="13" height="8" rx="2" />
        <circle className="wd-f-blue" style={{ stroke: 'none' }} cx="4" cy="13" r="1.5" />
        <circle className="wd-f-orange-mark" style={{ stroke: 'none' }} cx="8" cy="13" r="1.5" />
        <circle className="wd-f-pink" style={{ stroke: 'none' }} cx="12" cy="13" r="1.5" />
      </>
    ),
  },
  // (Header & Footer is the suite's `headerFooter`, @genoffice/ui/office-glyphs,
  // shared with Sheets)

  // ---- 16-unit rows ----
  section: {
    box: 16,
    // two slides under one blue section bracket
    body: () => (
      <>
        <path className="wd-s-blue" d="M1.5 5.5v-2h13v2" />
        <rect className="wd-f-paper" x="1.5" y="7.5" width="5.5" height="5" />
        <rect className="wd-f-paper" x="9" y="7.5" width="5.5" height="5" />
      </>
    ),
  },
  convertSmartArt: {
    box: 16,
    // three boxes in a process: across, then down and back
    body: () => (
      <>
        <rect className="wd-f-blue wd-s-blue" x="1.5" y="1.5" width="4" height="4" />
        <rect className="wd-f-blue-soft wd-s-blue" x="10.5" y="1.5" width="4" height="4" />
        <rect className="wd-f-paper wd-s-blue" x="1.5" y="10.5" width="4" height="4" />
        <path d="M6.5 3.5h2.5M7.8 2.3l1.2 1.2-1.2 1.2M12.5 6.5v6h-5.5M8.2 11.3 7 12.5l1.2 1.2" />
      </>
    ),
  },
  slideLayout16: {
    box: 16,
    // a slide split into a title bar and two content blocks
    body: () => (
      <>
        <Slide16 />
        <rect
          className="wd-f-blue"
          style={{ stroke: 'none' }}
          x="3"
          y="5"
          width="10"
          height="1.5"
        />
        <rect
          className="wd-f-shade"
          style={{ stroke: 'none' }}
          x="3"
          y="8"
          width="4.5"
          height="3"
        />
        <rect
          className="wd-f-shade"
          style={{ stroke: 'none' }}
          x="8.5"
          y="8"
          width="4.5"
          height="3"
        />
      </>
    ),
  },

  // ---- Animations ▸ Path ----
  pathAnimation: {
    box: 32,
    // a dashed motion path from a green start ring to a red arrowhead, unframed
    body: () => (
      <>
        <path style={{ strokeDasharray: '2 2' }} d={PATH32} />
        <circle className="wd-s-green" style={MARK} cx="5.5" cy="26.5" r="2" />
        <path className="wd-f-red" style={{ stroke: 'none' }} d="M23 10l3.5-6.5L30 10z" />
      </>
    ),
  },

  // ---- Picture Format ----
  removeBackground: {
    box: 32,
    // the kept half of a picture (sky, sun, mountain) beside the removed half:
    // the magenta "to remove" wash inside a dashed purple marquee
    body: () => (
      <>
        <rect
          className="wd-f-purple-soft"
          style={{ stroke: 'none' }}
          x="16.5"
          y="5.5"
          width="13"
          height="21"
        />
        <path className="wd-s-purple" style={{ strokeDasharray: '2 2' }} d="M17.5 5.5h12v21h-12" />
        <rect
          className="wd-f-paper"
          style={{ stroke: 'none' }}
          x="2.5"
          y="5.5"
          width="14"
          height="21"
        />
        <path
          className="wd-f-blue-light"
          style={{ stroke: 'none' }}
          d="M2.5 21.5l6-7 5 5 3-3v10h-14z"
        />
        <path className="wd-s-blue-fill" d="M2.5 21.5l6-7 5 5 3-3" />
        <circle className="wd-f-orange-mark" style={{ stroke: 'none' }} cx="7.5" cy="10" r="2.5" />
        <path d="M16.5 5.5h-14v21h14z" />
      </>
    ),
  },
  artisticEffects: {
    box: 32,
    // a picture frame, a sun, and a thick blue brush stroke waving across it
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="5.5" width="27" height="21" />
        <circle className="wd-f-orange-mark" style={{ stroke: 'none' }} cx="22.5" cy="11" r="2.5" />
        <path
          className="wd-s-blue"
          style={{ strokeWidth: 2.5 }}
          d="M6.5 20c3-5 6-5 9.5 0s6.5 5 9.5 0"
        />
        <path className="wd-s-blue" style={GREY} d="M6.5 14.5c3-4 6-4 9.5 0" />
      </>
    ),
  },
  compressPictures: {
    box: 32,
    // a smaller picture, four blue arrows pressing in on its corners
    body: () => (
      <>
        <Picture x={8.5} y={9.5} w={15} h={13} />
        <path
          className="wd-s-blue"
          d={
            arrow(2.5, 3.5, 6.5, 7.5) +
            arrow(29.5, 3.5, 25.5, 7.5) +
            arrow(2.5, 28.5, 6.5, 24.5) +
            arrow(29.5, 28.5, 25.5, 24.5)
          }
        />
      </>
    ),
  },

  // ---- Chart Design ----
  addChartElement: {
    box: 32,
    // a column chart, a green + over its upper-right corner
    body: () => (
      <>
        <rect className="wd-f-shade" x="4.5" y="15.5" width="5" height="12" />
        <rect className="wd-f-blue wd-s-blue" x="11.5" y="9.5" width="5" height="18" />
        <rect className="wd-f-blue-soft wd-s-blue" x="18.5" y="16.5" width="5" height="11" />
        <path d="M2.5 27.5h24" />
      </>
    ),
    knock: () => <Clear d="M25.5 2.5v9M21 7h9" />,
    badge: () => <path className="wd-s-green" style={MARK} d="M25.5 2.5v9M21 7h9" />,
  },
  quickLayout: {
    box: 32,
    // a chart frame laid out: a title bar, the plot, a legend at its right
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="4.5" width="27" height="23" />
        <rect
          className="wd-f-blue"
          style={{ stroke: 'none' }}
          x="6"
          y="7.5"
          width="15"
          height="2"
        />
        <g className="wd-f-shade">
          <rect x="6.5" y="17.5" width="3" height="6" />
          <rect className="wd-f-blue wd-s-blue" x="11" y="13.5" width="3" height="10" />
          <rect x="15.5" y="15.5" width="3" height="8" />
        </g>
        <path d="M5.5 23.5h14" />
        <g style={{ stroke: 'none' }}>
          <rect className="wd-f-blue" x="21.5" y="13.5" width="2" height="2" />
          <rect className="wd-f-orange-mark" x="21.5" y="17" width="2" height="2" />
          <rect className="wd-f-shade" x="21.5" y="20.5" width="2" height="2" />
        </g>
        <path style={GREY} d="M24.5 14.5h2.5M24.5 18h2.5M24.5 21.5h2.5" />
      </>
    ),
  },
  // ---- 3D Model ----

  // ---- Table Layout ----
  cellMargins: {
    box: 32,
    // a table cell, its dashed text area, four arrows pressing in from the edges
    body: () => (
      <>
        <rect className="wd-f-paper" x="3.5" y="3.5" width="25" height="25" />
        <rect
          style={{ ...GREY, strokeDasharray: '1.5 1.5' }}
          x="11.5"
          y="11.5"
          width="9"
          height="9"
        />
        <path
          className="wd-s-blue"
          d={
            arrow(16, 5.5, 16, 9.5, 2.5) +
            arrow(16, 26.5, 16, 22.5, 2.5) +
            arrow(5.5, 16, 9.5, 16, 2.5) +
            arrow(26.5, 16, 22.5, 16, 2.5)
          }
        />
      </>
    ),
  },

  // ---- Shape Format ----
  editShape: {
    box: 32,
    // an irregular blue outline, three of its edit points as square handles
    body: () => (
      <path
        className="wd-s-blue"
        d="M5 15C5 8 11 3.5 18 5c6 1.5 10.5 5.5 9 12-1.5 6.5-7 10.5-13 10C8 26.5 5 21 5 15z"
      />
    ),
    knock: () => (
      <>
        <rect x="15.5" y="2.5" width="5" height="5" />
        <rect x="24.5" y="14.5" width="5" height="5" />
        <rect x="2.5" y="12.5" width="5" height="5" />
      </>
    ),
    badge: () => (
      <g className="wd-f-paper">
        <rect x="16.5" y="3.5" width="3" height="3" />
        <rect x="25.5" y="15.5" width="3" height="3" />
        <rect x="3.5" y="13.5" width="3" height="3" />
      </g>
    ),
  },
  textOutline: {
    box: 32,
    // a capital A drawn as a hollow double contour in blue
    body: () => (
      <path
        className="wd-s-blue"
        d="M3.5 28.5 13 3.5h6l9.5 25h-6l-2.3-6.5h-8.4l-2.3 6.5zM13.5 16.5h5L16 9.3z"
      />
    ),
  },

  // ---- Table Layout ----
  tableSelect: {
    box: 32,
    // a 3 x 3 table, header row shaded, a pointer over its lower right
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="4.5" width="24" height="21" />
        <rect
          className="wd-f-shade"
          style={{ stroke: 'none' }}
          x="3"
          y="5"
          width="23"
          height="6.5"
        />
        <path d="M2.5 4.5h24v21h-24zM2.5 11.5h24M2.5 18.5h24M10.5 4.5v21M18.5 4.5v21" />
      </>
    ),
    knock: () => <Clear solid w={1} d={pointer(19.5, 16.5)} />,
    badge: () => <path className="wd-f-paper" d={pointer(19.5, 16.5)} />,
  },

  // ---- SmartArt Design ----
  smartArtToText: {
    box: 32,
    // the SmartArt boxes (upper left), an arrow turning down and out to three
    // text lines (lower right): the reverse of convertSmartArt
    body: () => (
      <>
        <path d="M11.5 7.5v2M6.5 9.5h10M6.5 9.5v2M16.5 9.5v2" />
        <rect className="wd-f-blue wd-s-blue" x="7.5" y="2.5" width="8" height="5" />
        <rect className="wd-f-blue-soft wd-s-blue" x="2.5" y="11.5" width="8" height="5" />
        <rect className="wd-f-paper wd-s-green" x="12.5" y="11.5" width="8" height="5" />
        <path className="wd-s-blue" d="M6.5 18.5v3a2 2 0 0 0 2 2h7M13 21l2.5 2.5L13 26" />
        <path d="M18.5 19.5h11M18.5 23.5h11M18.5 27.5h8" />
      </>
    ),
  },

  // ---- 3D Model ----
  model3dReset: {
    box: 32,
    // the plain cube, a blue reset arrow over its lower-right corner
    body: () => <Cube />,
    knock: () => <circle cx="24" cy="24" r="8.5" />,
    badge: () => (
      <path
        className="wd-s-blue"
        style={{ strokeWidth: 1.5 }}
        d={`${RESET_ARC32}${RESET_HEAD32}`}
      />
    ),
  },
  model3dFront: { box: 32, body: () => <Cube lit={['front']} /> },
  model3dBack: { box: 32, body: () => <Cube hidden="back" /> },
  model3dLeft: { box: 32, body: () => <Cube mirror lit={['side']} /> },
  model3dRight: { box: 32, body: () => <Cube lit={['side']} /> },
  model3dTop: { box: 32, body: () => <Cube lit={['top']} /> },
  model3dBottom: { box: 32, body: () => <Cube hidden="bottom" /> },
  model3dAboveFrontLeft: {
    box: 32,
    // the mirrored cube (top, front and left faces showing, all lit), a blue
    // view arrow coming in from the upper left
    body: () => <Cube mirror lit={['front']} soft={['top', 'side']} />,
    knock: () => <Clear d="M2 2.5l6.5 6.5M8.5 4.5V9H4" w={1.5} />,
    badge: () => (
      <path className="wd-s-blue" style={{ strokeWidth: 1.5 }} d="M2 2.5l6.5 6.5M8.5 4.5V9H4" />
    ),
  },

  // ---- big buttons PowerPoint draws its own (no Fluent on the 32 grid) ----
  newSlide: {
    box: 32,
    // Home / Insert ▸ New Slide: the slide (title, two text lines) with the
    // green + of New Window / New Comment over its upper-left corner
    body: () => (
      <>
        <Slide />
        <path d="M15.5 12.5h10" />
        <path style={GREY} d="M6.5 17.5h19M6.5 21.5h13" />
      </>
    ),
    knock: () => <Clear d={PLUS_MARK} />,
    badge: () => <path className="wd-s-green" style={MARK} d={PLUS_MARK} />,
  },
  formatPane: {
    box: 32,
    // Format Pane: a window, the pane down its right (soft blue, a blue edge)
    // holding three option sliders
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="4.5" width="27" height="23" />
        <rect
          className="wd-f-blue-soft"
          style={{ stroke: 'none' }}
          x="16"
          y="5"
          width="13"
          height="22"
        />
        <path className="wd-s-blue" d="M15.5 4.5v23" />
        <path style={GREY} d="M5.5 9.5h7M5.5 13.5h7M5.5 17.5h5" />
        <path d="M18.5 10.5h8M18.5 16h8M18.5 21.5h8" />
        <g className="wd-f-paper wd-s-blue">
          <circle cx="24" cy="10.5" r="1.5" />
          <circle cx="21" cy="16" r="1.5" />
          <circle cx="23.5" cy="21.5" r="1.5" />
        </g>
      </>
    ),
  },
  findReplace: {
    box: 32,
    // Home ▸ Find & Replace (Windows): the magnifier of View ▸ Zoom, a grey
    // text line under the lens and the found word in blue
    body: () => (
      <>
        <circle className="wd-f-paper" cx="12.5" cy="12.5" r="9" />
        <path d="M19 19l9 9" />
        <path className="wd-s-blue" style={{ strokeWidth: 1.5 }} d="M8.5 11h8" />
        <path style={GREY} d="M8.5 14.5h6" />
      </>
    ),
  },
  model3d: {
    box: 32,
    // Insert ▸ 3D Models: the cube, its front face soft blue
    body: () => <Cube soft={['front']} />,
  },
  video: {
    box: 32,
    // Insert ▸ Video: a film frame (perforated strips top and bottom), a blue
    // play triangle on its screen
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="5.5" width="27" height="21" />
        <path d="M2.5 10.5h27M2.5 21.5h27" />
        <g className="wd-f-shade" style={{ stroke: 'none' }}>
          {[5, 10, 15, 20, 25].map((x) => (
            <g key={x}>
              <rect x={x} y="7" width="2" height="2" />
              <rect x={x} y="23" width="2" height="2" />
            </g>
          ))}
        </g>
        <path className="wd-f-blue wd-s-blue" d="M13.5 12.5v6l5.5-3z" />
      </>
    ),
  },
  audio: {
    box: 32,
    // Insert ▸ Audio: the speaker of View ▸ Read Mode at full size, two blue
    // sound waves
    body: () => (
      <>
        <path className="wd-f-paper" d="M3.5 12.5h5l8-6.5v20l-8-6.5h-5z" />
        <path className="wd-s-blue" d="M20.5 12.5a5 5 0 0 1 0 7M23.5 8.5a10 10 0 0 1 0 15" />
      </>
    ),
  },
  selectPointer: {
    box: 32,
    // Draw ▸ Select: the pointer arrow
    body: () => <path className="wd-f-paper" d={pointer(9.5, 2.5, 1.8)} />,
  },
  lasso: {
    box: 32,
    // Draw ▸ Lasso Select: a dashed lasso loop, its tail trailing down, the
    // pointer over its lower right
    body: () => (
      <path
        style={{ strokeDasharray: '2 2' }}
        d="M9 17.5C4.5 16 2.5 13.5 2.5 11c0-4.5 5.5-7.5 12.5-7.5S27.5 6.5 27.5 11s-5.5 7.5-12.5 7.5c-2 0-4-.2-6-1zM9 17.5c-2 2.5-1.5 6 1.5 7.5"
      />
    ),
    knock: () => <Clear solid w={1} d={pointer(18.5, 14.5)} />,
    badge: () => <path className="wd-f-paper" d={pointer(18.5, 14.5)} />,
  },
  addAnimation: {
    box: 32,
    // Animations ▸ Add Animation: the effect star, a green + over its lower right
    body: () => <path className="wd-f-blue-soft" d={STAR} />,
    knock: () => <Clear d={PLUS_LR} />,
    badge: () => <path className="wd-s-green" style={MARK} d={PLUS_LR} />,
  },
  presenterView: {
    box: 32,
    // Slide Show ▸ Presenter View: a monitor on its stand showing the current
    // slide, the next one beside it and the notes under them
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="3.5" width="27" height="19" />
        <rect className="wd-s-blue" x="5.5" y="6.5" width="13" height="9" />
        <rect x="21.5" y="6.5" width="5" height="4" />
        <path style={GREY} d="M5.5 19h13M21.5 14h5M21.5 17h5" />
        <path d="M14.5 22.5v4M18.5 22.5v4M10.5 26.5h12" />
      </>
    ),
  },
  rehearseTimings: {
    box: 32,
    // Slide Show ▸ Rehearse Timings: the slide, a blue stopwatch over its
    // lower-right corner
    body: () => <TextSlide />,
    knock: () => (
      <>
        <circle cx="23.5" cy="23" r="8" />
        <rect x="19.5" y="12" width="8" height="5" />
      </>
    ),
    badge: () => (
      <g className="wd-s-blue">
        <circle className="wd-f-paper" cx="23.5" cy="23" r="6" />
        <path d="M23.5 14.5v2.5M21.5 14.5h4M23.5 19.5v3.5l2 2" />
      </g>
    ),
  },
  hideInk: {
    box: 32,
    // Review ▸ Hide Ink: the Draw pen and its stroke, crossed by the hide slash
    body: () => <InkPen />,
    knock: () => <Clear d={INK_SLASH} w={1.5} />,
    badge: () => <path style={{ strokeWidth: 1.5 }} d={INK_SLASH} />,
  },

  // ---- Table Layout ----
  tableDelete: {
    box: 32,
    // Delete: the table (header row shaded), the red × of Reject over its
    // lower-right corner
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="4.5" width="24" height="21" />
        <rect
          className="wd-f-shade"
          style={{ stroke: 'none' }}
          x="3"
          y="5"
          width="23"
          height="6.5"
        />
        <path d="M2.5 4.5h24v21h-24zM2.5 11.5h24M2.5 18.5h24M10.5 4.5v21M18.5 4.5v21" />
      </>
    ),
    knock: () => <Clear d={DELETE_LR} />,
    badge: () => <path className="wd-s-red" style={MARK} d={DELETE_LR} />,
  },
  insertRowAbove: {
    box: 32,
    // the table, its new top row in blue, a blue arrow at its left pointing up
    body: () => (
      <>
        <Grid x={8.5} y={5.5} w={21} h={21} rows={3} cols={3} />
        <Grid x={8.5} y={5.5} w={21} h={7} rows={1} cols={3} fill="wd-f-blue-soft" blue />
        <path className="wd-s-blue" d={arrow(4.5, 24.5, 4.5, 6.5)} />
      </>
    ),
  },
  insertRowBelow: {
    box: 32,
    body: () => (
      <>
        <Grid x={8.5} y={5.5} w={21} h={21} rows={3} cols={3} />
        <Grid x={8.5} y={19.5} w={21} h={7} rows={1} cols={3} fill="wd-f-blue-soft" blue />
        <path className="wd-s-blue" d={arrow(4.5, 7.5, 4.5, 25.5)} />
      </>
    ),
  },
  insertColLeft: {
    box: 32,
    // the table, its new left column in blue, a blue arrow above pointing left
    body: () => (
      <>
        <Grid x={5.5} y={8.5} w={21} h={21} rows={3} cols={3} />
        <Grid x={5.5} y={8.5} w={7} h={21} rows={3} cols={1} fill="wd-f-blue-soft" blue />
        <path className="wd-s-blue" d={arrow(24.5, 4.5, 6.5, 4.5)} />
      </>
    ),
  },
  insertColRight: {
    box: 32,
    body: () => (
      <>
        <Grid x={5.5} y={8.5} w={21} h={21} rows={3} cols={3} />
        <Grid x={19.5} y={8.5} w={7} h={21} rows={3} cols={1} fill="wd-f-blue-soft" blue />
        <path className="wd-s-blue" d={arrow(7.5, 4.5, 25.5, 4.5)} />
      </>
    ),
  },
  mergeCells: {
    box: 32,
    // two cells, the line between them dashed away, two blue arrows pressing
    // them together
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="8.5" width="27" height="15" />
        <path style={{ ...GREY, strokeDasharray: '1.5 1.5' }} d="M16 9.5v13" />
        <path
          className="wd-s-blue"
          d={arrow(5.5, 16, 12.5, 16, 2.5) + arrow(26.5, 16, 19.5, 16, 2.5)}
        />
      </>
    ),
  },
  splitCells: {
    box: 32,
    // one cell, a blue line splitting it, two blue arrows pushing the halves apart
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="8.5" width="27" height="15" />
        <path className="wd-s-blue" d="M16 8.5v15" />
        <path
          className="wd-s-blue"
          d={arrow(13, 16, 5.5, 16, 2.5) + arrow(19, 16, 26.5, 16, 2.5)}
        />
      </>
    ),
  },

  // ---- Chart Design / Picture Format / SmartArt ----
  changeColors: {
    box: 32,
    // Change Colors / Picture Color: a palette card of colour swatches, a
    // full-strength row over two lighter ones
    body: () => (
      <>
        <rect className="wd-f-paper" x="3.5" y="4.5" width="25" height="23" />
        <g style={{ stroke: 'none' }}>
          <rect className="wd-f-blue" x="7" y="8" width="5" height="5" />
          <rect className="wd-f-orange-mark" x="13.5" y="8" width="5" height="5" />
          <rect className="wd-f-pink" x="20" y="8" width="5" height="5" />
          <rect className="wd-f-blue-light" x="7" y="14" width="5" height="5" />
          <rect className="wd-f-tan" x="13.5" y="14" width="5" height="5" />
          <rect className="wd-f-purple-soft" x="20" y="14" width="5" height="5" />
          <rect className="wd-f-blue-soft" x="7" y="20" width="5" height="4" />
          <rect className="wd-f-shade" x="13.5" y="20" width="5" height="4" />
          <rect className="wd-f-metal" x="20" y="20" width="5" height="4" />
        </g>
      </>
    ),
  },
  editData: {
    box: 32,
    // the datasheet (header row shaded), the blue pencil of Track Changes over
    // its lower-right corner
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="4.5" width="24" height="21" />
        <rect
          className="wd-f-shade"
          style={{ stroke: 'none' }}
          x="3"
          y="5"
          width="23"
          height="4.5"
        />
        <path d="M2.5 9.5h24M2.5 14.5h24M2.5 19.5h24M8.5 4.5v21M17.5 4.5v21" />
      </>
    ),
    knock: () => <PencilClear {...EDIT_PENCIL} />,
    badge: () => <Pencil {...EDIT_PENCIL} />,
  },
  changeChartType: {
    box: 32,
    // a column chart, a pie chart standing in front of its lower-right corner
    body: () => (
      <>
        <rect className="wd-f-shade" x="3.5" y="12.5" width="4" height="10" />
        <rect className="wd-f-blue wd-s-blue" x="9.5" y="4.5" width="4" height="18" />
        <rect className="wd-f-blue-light" x="15.5" y="8.5" width="4" height="14" />
        <path d="M2 22.5h20" />
      </>
    ),
    knock: () => <circle cx="22.5" cy="22.5" r="9" />,
    badge: () => (
      <>
        <circle className="wd-f-paper" cx="22.5" cy="22.5" r="7" />
        <path className="wd-f-blue wd-s-blue" d="M22.5 22.5v-7a7 7 0 0 1 7 7z" />
      </>
    ),
  },
  corrections: {
    box: 32,
    // Picture Format ▸ Corrections: a frame holding a sun, half of it dark
    // (brightness / contrast), short rays round it
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="5.5" width="27" height="21" />
        <circle className="wd-f-paper" cx="16" cy="16" r="5" />
        <path className="wd-f-blue wd-s-blue" d="M16 11a5 5 0 0 1 0 10z" />
        <path
          style={GREY}
          d="M16 7.5v1.5M16 23v1.5M7.5 16H9M23 16h1.5M10 10l1.1 1.1M20.9 20.9 22 22M22 10l-1.1 1.1M11.1 20.9 10 22"
        />
      </>
    ),
  },
  transparency: {
    box: 32,
    // Picture Format ▸ Transparency: the picture's mountain and sun washed
    // out over a checkerboard
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="6.5" width="27" height="18" />
        <g className="wd-f-shade" style={{ stroke: 'none' }}>
          {[0, 1, 2, 3].flatMap((r) =>
            [0, 1, 2, 3, 4, 5]
              .filter((c) => (r + c) % 2 === 0)
              .map((c) => (
                <rect
                  key={`${r}${c}`}
                  x={2.5 + c * 4.5}
                  y={6.5 + r * 4.5}
                  width="4.5"
                  height="4.5"
                />
              )),
          )}
        </g>
        <g style={{ opacity: 0.6 }}>
          <path
            className="wd-f-blue-light"
            style={{ stroke: 'none' }}
            d="M2.5 20.5l7-7 7 7 4-4 9 8h-27z"
          />
          <circle className="wd-f-orange-mark" style={{ stroke: 'none' }} cx="22" cy="11" r="2.5" />
        </g>
        <path className="wd-s-blue" d="M2.5 20.5l7-7 7 7 4-4 9 8" />
        <rect x="2.5" y="6.5" width="27" height="18" />
      </>
    ),
  },

  // ---- Home ▸ Paragraph row ----
  alignText16: {
    box: 16,
    // Align Text: a text box of grey lines, a blue up / down arrow at its side
    body: () => (
      <>
        <rect className="wd-f-paper" x="1.5" y="1.5" width="9" height="13" />
        <path style={GREY} d="M3.5 5.5h5M3.5 8h5M3.5 10.5h3" />
        <path
          className="wd-s-blue"
          d="M13.5 2v12M11.8 3.7 13.5 2l1.7 1.7M11.8 12.3l1.7 1.7 1.7-1.7"
        />
      </>
    ),
  },

  // ---- Arrange menu: the rest of Docs' Arrange family (layout.tsx), a
  // 32-unit box drawn at 16 in the menu ----
  arrangeToFront: {
    box: 32,
    // Bring to Front: the tan square in front of two white ones
    body: () => (
      <>
        <rect className="wd-f-paper" x="3.5" y="3.5" width="12" height="12" />
        <rect className="wd-f-paper" x="16.5" y="16.5" width="12" height="12" />
        <rect className="wd-f-tan" x="9.5" y="9.5" width="13" height="13" />
      </>
    ),
  },
  arrangeToBack: {
    box: 32,
    // Send to Back: the tan square tucked behind two white ones
    body: () => <rect className="wd-f-tan" x="9.5" y="9.5" width="13" height="13" />,
    knock: () => (
      <>
        <rect x="3.5" y="3.5" width="12" height="12" />
        <rect x="16.5" y="16.5" width="12" height="12" />
      </>
    ),
    badge: () => (
      <>
        <rect className="wd-f-paper" x="3.5" y="3.5" width="12" height="12" />
        <rect className="wd-f-paper" x="16.5" y="16.5" width="12" height="12" />
      </>
    ),
  },
  arrangeUngroup: {
    box: 32,
    // Ungroup: the group's two squares pulled apart, each with its own
    // handles at two corners
    body: () => (
      <>
        <rect className="wd-f-paper" x="4.5" y="4.5" width="11" height="11" />
        <rect className="wd-f-paper" x="16.5" y="16.5" width="11" height="11" />
      </>
    ),
    knock: () => (
      <>
        <rect x="2" y="2" width="5" height="5" />
        <rect x="13" y="13" width="5" height="5" />
        <rect x="14" y="14" width="5" height="5" />
        <rect x="25" y="25" width="5" height="5" />
      </>
    ),
    badge: () => (
      <g className="wd-f-shade">
        <rect x="3" y="3" width="3" height="3" />
        <rect x="14" y="14" width="3" height="3" />
        <rect x="15" y="15" width="3" height="3" />
        <rect x="26" y="26" width="3" height="3" />
      </g>
    ),
  },
  arrangeRegroup: {
    box: 32,
    // Regroup: the Group glyph, a blue return arrow in place of its upper-right
    // handle
    body: () => (
      <>
        <rect className="wd-f-paper" x="7.5" y="7.5" width="12" height="12" />
        <g className="wd-f-shade">
          <rect x="3.5" y="3.5" width="3" height="3" />
          <rect x="3.5" y="25.5" width="3" height="3" />
          <rect x="25.5" y="25.5" width="3" height="3" />
        </g>
      </>
    ),
    knock: () => (
      <>
        <rect x="12.5" y="12.5" width="12" height="12" />
        <circle cx="25" cy="7" r="6.5" />
      </>
    ),
    badge: () => (
      <>
        <rect className="wd-f-paper" x="12.5" y="12.5" width="12" height="12" />
        <path
          className="wd-s-blue"
          style={{ strokeWidth: 1.5 }}
          d="M29 7a4 4 0 1 1-1.2-2.85M28.2 1.5v3h-3"
        />
      </>
    ),
  },
  arrangeRotateLeft: {
    box: 32,
    // Rotate Left: Docs' Rotate (arrangeRotate) mirrored, the blue arrow
    // sweeping over the right triangle towards the left
    body: () => (
      <g transform="matrix(-1 0 0 1 32 0)">
        <path className="wd-f-paper" d="M3.5 26.5h12v-12z" />
        <path className="wd-f-shade" d="M17.5 26.5v-12l12 12z" />
        <path className="wd-s-blue" d="M5.5 13.5c0-5 3.5-8.5 8.5-8.5h4.5M15.5 2l3 3-3 3" />
      </g>
    ),
  },
  // Format pane tabs, as in the Docs format panes
  paneFill: {
    box: 32,
    body: () => (
      <>
        <path d="M9.5 12V6.5a4 4 0 0 1 8 0V10" />
        <path className="wd-f-paper" d="M13.5 6.5l10 10-10 10-10-10z" />
        <path
          className="wd-f-blue wd-s-blue"
          d="M18.5 11.5c6-.5 9.5 3 9.5 8.5v5.5c-3 0-3.5-2.5-4.5-9z"
        />
      </>
    ),
  },
  paneLayout: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper" x="9.5" y="9.5" width="19" height="19" />
        <path d="M9.5 2.5v4M28.5 2.5v4M9.5 4.5h19M2.5 9.5h4M2.5 28.5h4M4.5 9.5v19" />
        <path
          className="wd-s-blue"
          d="M19 12.5v13M12.5 19h13M17 14.5l2-2 2 2M17 23.5l2 2 2-2M14.5 17l-2 2 2 2M23.5 17l2 2-2 2"
        />
      </>
    ),
  },
  panePicture: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="5.5" width="27" height="21" />
        <path
          className="wd-f-blue-light"
          style={{ stroke: 'none' }}
          d="M2.5 26.5v-5l7-7 7 7 4-4 9 8.5v.5z"
        />
        <path className="wd-s-blue-fill" d="M2.5 21.5l7-7 7 7 4-4 9 8.5" />
        <circle className="wd-f-orange-mark" cx="22.5" cy="11" r="2.2" style={{ stroke: 'none' }} />
        <rect x="2.5" y="5.5" width="27" height="21" />
      </>
    ),
  },
  paneTextFill: {
    box: 32,
    body: () => (
      <>
        <path d="M7.5 21.5L15 4.5h2l7.5 17M10.6 15.5h10.8" style={{ strokeWidth: 2.4 }} />
        <rect className="wd-f-blue wd-s-blue" x="5.5" y="25.5" width="21" height="3" />
      </>
    ),
  },
  paneTextEffects: {
    box: 32,
    body: () => (
      <>
        <path
          className="wd-f-paper wd-s-blue"
          d="M5.5 19.5l8-17h5l8 17h-4.6l-1.7-4h-8.4l-1.7 4zM13.4 12h5.2L16 5.8z"
        />
        <path
          className="wd-s-blue"
          style={{ opacity: 0.45 }}
          d="M5.5 22.5l3.2 7M26.5 22.5l-3.2 7M10.1 22.5l1.7 4h8.4l1.7-4"
        />
      </>
    ),
  },
  // Effects: a five-sided shape
  paneEffects: {
    box: 32,
    body: () => <path className="wd-f-paper" d="M16 4.5l12 9-4.5 14h-15L4 13.5z" />,
  },
  // Text Box: a frame with an A over two lines of text
  paneTextBox: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper" x="3.5" y="4.5" width="25" height="23" />
        <path className="wd-s-blue" d="M7.5 16.5l4-9 4 9M9 13.5h5" />
        <path d="M18.5 10.5h6M18.5 15.5h6M7.5 21.5h17" />
      </>
    ),
  },
} satisfies Record<string, Glyph>

export type SlidesGlyphName = keyof typeof SLIDES_GLYPHS
