import type { Glyph } from '@genoffice/ui/word-glyph'

/**
 * Docs' own Review / View / Draw glyphs (see word-icons.tsx for the grid
 * and colour classes). 32-unit glyphs sit on big buttons and in the wide
 * (`data-wide`) stacks; 16-unit glyphs on the plain small stacks.
 */

/** Insert's dog-eared page, shared so every page glyph lines up across the ribbon */
const PAGE = 'M6.5 2.5h13l6 6v21h-19z'
const FOLD = 'M19.5 2.5v6h6'
/** the same page at 16 */
const PAGE16 = 'M3.5 1.5h7l3 3v11h-10z'
const FOLD16 = 'M10.5 1.5v3h3'
/** text lines are drawn a step lighter than outlines */
const GREY = { opacity: 0.55 }
/** the comment bubble (as Insert > Comment): wide, a slim tail at its lower left */
const BUBBLE = 'M3.5 3.5h26v18h-18l-6 6v-6h-2z'
/** a magnifier on the 32 grid: a large thin lens and a thin handle */
const LENS = { cx: 12.5, cy: 12.5, r: 9 }
const HANDLE = 'M19 19l9 9'

/** the page, outline whole: marks are drawn over it, never cut into it */
function Page() {
  return (
    <>
      <path className="wd-f-paper" d={PAGE} />
      <path d={FOLD} />
    </>
  )
}

function Page16() {
  return (
    <>
      <path className="wd-f-paper" d={PAGE16} />
      <path d={FOLD16} />
    </>
  )
}

/**
 * Corner marks (+, ×, ✓, arrows, lock, tag, moon, globe...) are badges: the
 * host (page, bubble, window, book) keeps its full size and position, the
 * mark is drawn in `badge`, and `knock` clears 2 units round it so the host's
 * outline and fill stop short of the mark with a clean gap.
 */
/** badge strokes share the New Comment + weight */
const MARK = { strokeWidth: 1.8 }
/** the clearance round a stroked mark: the same path, 2 units wider each side */
function Clear({ d, w = 1.8, solid }: { d: string; w?: number; solid?: boolean }) {
  return <path style={{ fill: solid ? undefined : 'none', strokeWidth: w + 4 }} d={d} />
}

/** the changes page: the shared page carrying three short red markup lines */
const CHANGE_MARKUP = 'M10.5 10.5h11M10.5 14.5h11M10.5 18.5h5'

function ChangePage() {
  return (
    <>
      <Page />
      <path className="wd-s-red" d={CHANGE_MARKUP} />
    </>
  )
}

/** the bubble at full size, its tail line drawn as Insert > Comment */
function Bubble() {
  return (
    <>
      <path className="wd-f-paper" d={BUBBLE} />
      <path style={{ strokeWidth: 1.6 }} d="M11.5 21.5 5.5 27.5" />
    </>
  )
}

/** a plain open book: two equal rectangular leaves on a straight spine */
function Book() {
  return (
    <>
      <rect className="wd-f-paper" x="3.5" y="5.5" width="25" height="22" />
      <path d="M16 5.5v22" />
    </>
  )
}

function Magnifier() {
  return (
    <>
      <circle className="wd-f-paper" {...LENS} />
      <path d={HANDLE} />
    </>
  )
}

/**
 * GenOffice's pencil, built upright round (0,0) and turned 45° so it lies
 * tip down-left like Word's: a square end with one band, a straight body,
 * a short straight cone and a small solid lead. `end` / `body` / `tip` are
 * lengths along its axis.
 */
function Pencil({
  cx,
  cy,
  end,
  body,
  tip,
  tone,
}: {
  cx: number
  cy: number
  end: number
  body: number
  tip: number
  tone?: 'blue'
}) {
  const ink = tone ? `wd-s-${tone}` : undefined
  return (
    <g transform={`translate(${cx} ${cy}) rotate(45)`}>
      <path
        className={ink ? `wd-f-paper ${ink}` : 'wd-f-paper'}
        d={pencilOutline(end, body, tip)}
      />
      <path className={ink} d={`M-2 ${2.5 - end}h4M-2 ${body}h4`} />
      <path
        className={tone ? 'wd-f-blue-mark' : undefined}
        style={{ fill: tone ? undefined : 'currentColor', stroke: 'none' }}
        d={`M-.9 ${body + tip - 2}h1.8L0 ${body + tip}z`}
      />
    </g>
  )
}

const pencilOutline = (end: number, body: number, tip: number) =>
  `M-2 ${-end}h4v${end + body}l-2 ${tip}-2 ${-tip}z`

/** the clearance round a Pencil with the same placement */
function PencilClear({
  cx,
  cy,
  end,
  body,
  tip,
}: {
  cx: number
  cy: number
  end: number
  body: number
  tip: number
}) {
  return (
    <g transform={`translate(${cx} ${cy}) rotate(45)`}>
      <Clear solid w={1} d={pencilOutline(end, body, tip)} />
    </g>
  )
}

/** blue "100" figures, 3.5 wide and 7 tall (y 22.5-29.5); `x` is the left edge */
const ONE = (x: number) => `M${x + 0.5} 23.5l2-1v7`
const ZERO = (x: number) => `M${x + 1.75} 22.5c-2.4 0-2.4 7 0 7s2.4-7 0-7z`

/** comment badges, over the bubble's top-left corner where New Comment's + sits */
const DELETE_MARK = 'M3 2.5l9 9M12 2.5l-9 9'
const RESOLVE_MARK = 'M2.5 7l3.5 3.5L13 3'
const PREV_COMMENT_MARK = 'M13.5 7h-11M6.5 3l-4 4 4 4'
const NEXT_COMMENT_MARK = 'M2.5 7h11M9.5 3l4 4-4 4'
const PLUS_MARK = 'M8 1.5v11M2.5 7h11'
/** the AI sparkle, a four-point star over the bubble's lower-right corner */
const AI_SPARKLE = 'M25.5 18.5c.5 3 2 4.5 5 5-3 .5-4.5 2-5 5-.5-3-2-4.5-5-5 3-.5 4.5-2 5-5z'
/** change badges, over the page's lower-right corner */
const ACCEPT_MARK = 'M16 24.5l4 4 9.5-10'
const REJECT_MARK = 'M20.5 20.5l9 9M29.5 20.5l-9 9'
const PREV_CHANGE_MARK = 'M29.5 25.5h-12M21.5 21.5l-4 4 4 4'
const NEXT_CHANGE_MARK = 'M17.5 25.5h12M25.5 21.5l4 4-4 4'
const TRACK_PENCIL = { cx: 24, cy: 22, end: 7, body: 6, tip: 4 }
const SPEAKER = 'M17.5 22.5h3l4-3v11l-4-3h-3z'
const SPEAKER_WAVES = 'M26.5 22.5a3 3 0 0 1 0 5M28.5 20.5a6 6 0 0 1 0 9'
const MOON = 'M25 18.6A5.5 5.5 0 1 0 29.5 26 4.5 4.5 0 0 1 25 18.6z'
const FOCUS_PAGE = 'M10.5 7.5h8l3.5 3.5v13.5h-11.5z'
const SWITCH_ARROW = 'M6.5 17.5c-2.5 3-2.5 9 2 9h4.5M10 23l3.5 3.5-3.5 3.5'

/** the Language letters stand unframed: a heavier line, the same at every size */
const LETTER_LINE = { strokeWidth: 1.25, vectorEffect: 'non-scaling-stroke' } as const

export const REVIEW_VIEW_DRAW_GLYPHS = {
  // ---- Review ▸ Proofing ----
  reviewSpelling: {
    box: 32,
    // a thin lowercase "abc", our green check badge centred under it
    body: () => (
      <>
        <path d="M11 8.5v7M11 12a3 3.5 0 1 1-6 0 3 3.5 0 1 1 6 0M13.5 4v11.5M20 12a3 3.5 0 1 1-6.5 0 3 3.5 0 1 1 6.5 0M27.5 9.6a3 3.5 0 1 0 0 4.8" />
        <path className="wd-s-green" d="M7.5 24.5l5.5 5 11.5-11.5" />
      </>
    ),
  },
  reviewThesaurus: {
    box: 32,
    // an open book, plain rectangular leaves; one red line leads the left leaf
    body: () => (
      <>
        <Book />
        <path className="wd-s-red" d="M7 11.5h5.5" />
        <path style={GREY} d="M7 15.5h5.5M7 19.5h5.5M19.5 11.5h5.5M19.5 15.5h5.5M19.5 19.5h5.5" />
      </>
    ),
  },
  reviewWordCount: {
    box: 32,
    // text lines, a blue "123" set into the lower right
    body: () => (
      <>
        <path d="M2.5 6.5h27M2.5 11.5h27M2.5 16.5h27M2.5 21.5h5M2.5 26.5h5" />
        <path
          className="wd-s-blue"
          d="M12 21l2.5-1.5v10M17.5 21.5a2.4 2.4 0 0 1 4.6 1c0 2.7-4.6 4.5-4.6 7h5M24.5 20.7a2.4 2.4 0 0 1 4.6.8c0 1.5-1 2.3-2.6 2.3 1.8 0 2.9 1 2.9 2.7a2.6 2.6 0 0 1-5 1"
        />
      </>
    ),
  },
  // ---- Review ▸ Language ----
  reviewLanguage: {
    box: 32,
    // a tall thin "A", a blue Hangul syllable raised behind it
    body: () => (
      <>
        <path
          className="wd-s-blue"
          style={LETTER_LINE}
          d="M11.5 4.5h9c0 5-1.5 8.5-6 11.5M25.5 3.5v20.5M25.5 12.5h4"
        />
        <path style={LETTER_LINE} d="M2.5 29.5l7.5-17 7.5 17M5.3 23.5h9.4" />
      </>
    ),
  },
  // ---- Review ▸ Comments ----
  // The full bubble (as Insert > Comment); each mark sits over its top-left
  // corner, the outline stopping short of it.
  reviewDeleteComment: {
    box: 32,
    body: () => <Bubble />,
    knock: () => <Clear d={DELETE_MARK} />,
    badge: () => <path className="wd-s-red" style={MARK} d={DELETE_MARK} />,
  },
  reviewResolve: {
    box: 32,
    body: () => <Bubble />,
    knock: () => <Clear d={RESOLVE_MARK} />,
    badge: () => <path className="wd-s-green" style={MARK} d={RESOLVE_MARK} />,
  },
  reviewPrevComment: {
    box: 32,
    body: () => <Bubble />,
    knock: () => <Clear d={PREV_COMMENT_MARK} />,
    badge: () => <path className="wd-s-blue" style={MARK} d={PREV_COMMENT_MARK} />,
  },
  reviewNextComment: {
    box: 32,
    body: () => <Bubble />,
    knock: () => <Clear d={NEXT_COMMENT_MARK} />,
    badge: () => <path className="wd-s-blue" style={MARK} d={NEXT_COMMENT_MARK} />,
  },
  reviewShowComments: {
    box: 32,
    // one plain bubble
    body: () => <Bubble />,
  },
  // AI Comments: the same bubble as its neighbours, the AI sparkle (brand
  // colour) as a badge over its lower-right corner, the outline stopping short
  reviewAiComments: {
    box: 32,
    body: () => <Bubble />,
    knock: () => <Clear solid w={1.5} d={AI_SPARKLE} />,
    badge: () => <path className="wd-s-ai" style={{ strokeWidth: 1.5 }} d={AI_SPARKLE} />,
  },
  // ---- Review ▸ Tracking ----
  reviewTrackChanges: {
    box: 32,
    // the marked page, a blue pencil (our construction) lying over its
    // lower-right corner
    body: () => <ChangePage />,
    knock: () => <PencilClear {...TRACK_PENCIL} />,
    badge: () => <Pencil {...TRACK_PENCIL} tone="blue" />,
  },
  reviewDisplayForReview: {
    box: 16,
    // one page handed on to a second, a blue arrow between them
    body: () => (
      <>
        <path className="wd-f-paper" d="M1.5 1.5h4l2 2v6h-6z" />
        <path d="M5.5 1.5v2h2" />
        <path style={GREY} d="M3 5.5h2.5M3 7.5h2.5" />
        <path className="wd-f-paper" d="M8.5 6.5h4l2 2v6h-6z" />
        <path d="M12.5 6.5v2h2" />
        <path className="wd-s-red" d="M10 10.5h2.5M10 12.5h2.5" />
        <path className="wd-s-blue" d="M2.5 11.5v2h4M5 12l1.5 1.5L5 15" />
      </>
    ),
  },
  reviewShowMarkup: {
    box: 16,
    // the page carrying two short red marks
    body: () => (
      <>
        <Page16 />
        <path className="wd-s-red" d="M5.5 7.5h3M5.5 10.5h3" />
      </>
    ),
  },
  reviewReviewingPane: {
    box: 32,
    // a window with a title strip and a pane at its left, a blue arrow
    // leading out of the pane
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="6.5" width="27" height="21" />
        <path d="M2.5 10.5h27M9.5 10.5v17" />
        <path className="wd-s-blue" d="M7.5 18h14M16.5 13l5 5-5 5" />
      </>
    ),
  },
  // ---- Review ▸ Changes ----
  // The full marked page; each mark sits over its lower-right corner.
  reviewAccept: {
    box: 32,
    body: () => <ChangePage />,
    knock: () => <Clear d={ACCEPT_MARK} />,
    badge: () => <path className="wd-s-green" style={MARK} d={ACCEPT_MARK} />,
  },
  reviewReject: {
    box: 32,
    body: () => <ChangePage />,
    knock: () => <Clear d={REJECT_MARK} />,
    badge: () => <path className="wd-s-red" style={MARK} d={REJECT_MARK} />,
  },
  reviewPrevChange: {
    box: 32,
    body: () => <ChangePage />,
    knock: () => <Clear d={PREV_CHANGE_MARK} />,
    badge: () => <path className="wd-s-blue" style={MARK} d={PREV_CHANGE_MARK} />,
  },
  reviewNextChange: {
    box: 32,
    body: () => <ChangePage />,
    knock: () => <Clear d={NEXT_CHANGE_MARK} />,
    badge: () => <path className="wd-s-blue" style={MARK} d={NEXT_CHANGE_MARK} />,
  },
  // ---- Review ▸ Compare ----
  reviewCompare: {
    box: 32,
    // a blue-edged page in front of a second, whole page; the back page's
    // edge stops at the front page's outline
    body: () => (
      <>
        <rect className="wd-f-paper" x="11.5" y="3.5" width="18" height="24" />
        <path style={GREY} d="M22.5 11.5h4M22.5 15.5h4M22.5 19.5h4" />
      </>
    ),
    knock: () => <rect x="3" y="6" width="18" height="24" />,
    badge: () => (
      <>
        <rect className="wd-f-paper wd-s-blue" x="3.5" y="6.5" width="17" height="23" />
        <path style={GREY} d="M6.5 14.5h11M6.5 18.5h11M6.5 22.5h11" />
      </>
    ),
  },
  // ---- Review ▸ Protect ----
  reviewProtect: {
    box: 32,
    // the full page, a tan padlock over its lower-right corner; our lock: a
    // rounded body, a narrow round shackle and a keyhole
    body: () => <Page />,
    knock: () => (
      <>
        <rect x="19.5" y="19.5" width="13" height="13" rx="3.5" />
        <path d="M20.5 22v-4a5.5 5.5 0 0 1 11 0v4z" />
      </>
    ),
    badge: () => (
      <>
        <g className="wd-f-orange-mark" style={{ stroke: 'none' }}>
          <path d="M22.5 22v-4a3.5 3.5 0 0 1 7 0v4H28v-4a2 2 0 0 0-4 0v4z" />
          <rect x="21.5" y="21.5" width="9" height="9" rx="1.5" />
        </g>
        <rect
          className="wd-f-tan"
          style={{ stroke: 'none' }}
          x="22.5"
          y="22.5"
          width="7"
          height="7"
          rx="0.75"
        />
        <g className="wd-f-orange-mark" style={{ stroke: 'none' }}>
          <circle cx="26" cy="25.5" r="1.1" />
          <rect x="25.5" y="25.5" width="1" height="2.5" />
        </g>
      </>
    ),
  },
  reviewReadOnly: {
    box: 32,
    // a long pencil (our construction), a red no-entry ring at its lower right
    // (raised a unit so the ring is not clipped by the box); the pencil stops
    // at the ring's outline
    body: () => <Pencil cx={16.5} cy={15.5} end={14} body={11} tip={5} />,
    knock: () => <circle cx="24" cy="24.5" r="7" />,
    badge: () => (
      <>
        <circle className="wd-s-red" cx="24" cy="24.5" r="6.5" />
        <path className="wd-s-red" d="M19.4 19.9l9.2 9.2" />
      </>
    ),
  },

  // ---- View ▸ Views ----
  viewPrint: {
    box: 32,
    // a plain page (no dog-ear), five even text lines
    body: () => (
      <>
        <rect className="wd-f-paper" x="5.5" y="3.5" width="21" height="26" />
        <path style={GREY} d="M9.5 8.5h14M9.5 12.5h14M9.5 16.5h14M9.5 20.5h14M9.5 24.5h14" />
      </>
    ),
  },
  viewWeb: {
    box: 32,
    // a wide page with text and a picture frame, a blue globe over its
    // lower-right corner; our globe: one meridian, one equator
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="6.5" width="27" height="21" />
        <path style={GREY} d="M5.5 10.5h9M5.5 14.5h9M5.5 18.5h9M5.5 22.5h9" />
        <rect style={GREY} x="17.5" y="10.5" width="8" height="5" />
      </>
    ),
    knock: () => <circle cx="24.5" cy="25" r="7.5" />,
    badge: () => (
      <g className="wd-s-blue">
        <circle className="wd-f-paper" cx="24.5" cy="25" r="5.5" />
        <ellipse cx="24.5" cy="25" rx="2.2" ry="5.5" />
        <path d="M19 25h11" />
      </g>
    ),
  },
  viewOutline: {
    box: 16,
    // a frame of bulleted lines
    body: () => (
      <>
        <rect className="wd-f-paper" x="1.5" y="1.5" width="13" height="13" />
        <path style={GREY} d="M3.5 5.5h1M5.5 5.5h7M3.5 8.5h1M5.5 8.5h5M3.5 11.5h1M5.5 11.5h7" />
      </>
    ),
  },
  viewDraft: {
    box: 16,
    // a frame of plain lines
    body: () => (
      <>
        <rect className="wd-f-paper" x="1.5" y="1.5" width="13" height="13" />
        <path style={GREY} d="M3.5 5.5h9M3.5 8.5h9M3.5 11.5h9" />
      </>
    ),
  },
  // ---- View ▸ Immersive ----
  viewFocus: {
    box: 32,
    // a shaded plate with corner marks, the page at its centre. The plate is
    // the shade fill under an ink outline; the shade is cut away under the
    // page, so the page reads as its own sheet on the ribbon colour in both
    // themes. Ours: the plate is outlined, its corner marks are plain ink
    // brackets inside it, and the page is our shared one.
    body: () => (
      <>
        <rect className="wd-f-shade" x="2.5" y="2.5" width="27" height="27" />
        <path d="M5.5 9.5v-4h4M22.5 5.5h4v4M26.5 22.5v4h-4M9.5 26.5h-4v-4" />
      </>
    ),
    knock: () => <path d={FOCUS_PAGE} />,
    badge: () => (
      <>
        <path className="wd-f-paper" d={FOCUS_PAGE} />
        <path d="M18.5 7.5V11H22" />
      </>
    ),
  },
  viewStory: {
    box: 32,
    // an open book, plain rectangular leaves
    body: () => (
      <>
        <Book />
        <path
          style={GREY}
          d="M7 11.5h5.5M7 15.5h5.5M7 19.5h5.5M19.5 11.5h5.5M19.5 15.5h5.5M19.5 19.5h5.5"
        />
      </>
    ),
  },
  viewRead: {
    box: 32,
    // the open book, a blue speaker sounding over its lower-right corner; our
    // speaker: a square box, a straight cone and two even arcs
    body: () => (
      <>
        <Book />
        <path style={GREY} d="M7 11.5h5.5M7 15.5h5.5M7 19.5h5.5M19.5 11.5h5.5M19.5 15.5h5.5" />
      </>
    ),
    knock: () => (
      <>
        <Clear solid w={1} d={SPEAKER} />
        <Clear w={1} d={SPEAKER_WAVES} />
      </>
    ),
    badge: () => (
      <g className="wd-s-blue">
        <path className="wd-f-paper" d={SPEAKER} />
        <path d={SPEAKER_WAVES} />
      </g>
    ),
  },
  viewPagePreview: {
    box: 32,
    // the page, a blue magnifier over its lower-right corner
    body: () => (
      <>
        <Page />
        <path d="M10.5 7.5h9M10.5 10.5h6" />
      </>
    ),
    knock: () => (
      <>
        <circle cx="18.5" cy="20" r="8" />
        <Clear w={2.2} d="M23 24.5l5 5" />
      </>
    ),
    badge: () => (
      <g className="wd-s-blue">
        <circle className="wd-f-paper" cx="18.5" cy="20" r="6" />
        <path style={{ strokeWidth: 2.2 }} d="M23 24.5l5 5" />
      </g>
    ),
  },
  // ---- View ▸ Show ----
  viewRuler: {
    box: 16,
    body: () => (
      <>
        <rect className="wd-f-paper" x="1.5" y="4.5" width="13" height="7" />
        <path d="M4.5 4.5v3M7.5 4.5v2M10.5 4.5v3" />
      </>
    ),
  },
  viewGridlines: {
    box: 16,
    body: () => (
      <>
        <rect className="wd-f-paper" x="1.5" y="1.5" width="13" height="13" />
        <path
          style={{ strokeDasharray: '1 1' }}
          d="M1.5 5.5h13M1.5 10.5h13M5.5 1.5v13M10.5 1.5v13"
        />
      </>
    ),
  },
  viewNavPane: {
    box: 16,
    // a window with the headings pane down its left
    body: () => (
      <>
        <rect className="wd-f-paper" x="1.5" y="2.5" width="13" height="11" />
        <path d="M6.5 2.5v11M3 5.5h2M3 8h2M3 10.5h2" />
        <path className="wd-s-blue" d="M8.5 5.5h4" />
        <path d="M8.5 8h4M8.5 10.5h3" />
      </>
    ),
  },
  // ---- View ▸ Zoom ----
  viewZoom: {
    box: 32,
    body: () => <Magnifier />,
  },
  viewZoomOut: {
    box: 32,
    body: () => (
      <>
        <Magnifier />
        <path className="wd-s-blue" d="M8 12.5h9" />
      </>
    ),
  },
  viewZoomIn: {
    box: 32,
    body: () => (
      <>
        <Magnifier />
        <path className="wd-s-blue" d="M8 12.5h9M12.5 8v9" />
      </>
    ),
  },
  viewZoom100: {
    box: 32,
    // the full page, a blue "100" tag over its lower-right corner. Soft-blue
    // ground, blue edge and blue figures: pale tag with blue digits in light,
    // navy tag with bright digits in dark.
    body: () => <Page />,
    knock: () => <rect x="9.5" y="17.5" width="23" height="15" rx="3" />,
    badge: () => (
      <>
        <rect
          className="wd-f-blue-soft wd-s-blue"
          x="11.5"
          y="19.5"
          width="19"
          height="11"
          rx="1"
        />
        <path
          className="wd-s-blue"
          d={`${ONE(13.5)}${ZERO(18.5)}${ZERO(24)}`}
          transform="translate(0 -1)"
        />
      </>
    ),
  },
  viewOnePage: {
    box: 16,
    // one page of text lines
    body: () => (
      <>
        <rect className="wd-f-paper" x="3" y="1.5" width="10" height="13" />
        <path style={GREY} d="M5 4.5h5M5 6.5h5M5 8.5h5M5 10.5h5M5 12.5h3" />
      </>
    ),
  },
  viewMultiPage: {
    box: 16,
    // two pages side by side in one frame
    body: () => (
      <>
        <rect className="wd-f-paper" x="1.5" y="2.5" width="13" height="11" />
        <path d="M8.5 2.5v11" />
        <path style={GREY} d="M3.5 5.5h3M3.5 8.5h3M3.5 11.5h2M10.5 5.5h2M10.5 8.5h2M10.5 11.5h1" />
      </>
    ),
  },
  viewPageWidth: {
    box: 16,
    // the head of a page, a blue arrow stretched out under it
    body: () => (
      <>
        <path className="wd-f-paper" d="M3.5 8.5v-7h9v7" />
        <path
          className="wd-s-blue"
          d="M1.5 12.5h5M3.5 10.5l-2 2 2 2M9.5 12.5h5M12.5 10.5l2 2-2 2"
        />
      </>
    ),
  },
  // ---- View ▸ Window ----
  viewNewWindow: {
    box: 32,
    // the full window with a grey title bar, a green + over its top-left
    // corner (as Insert > Comment)
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="6.5" width="27" height="21" />
        <rect
          className="wd-f-shade"
          style={{ stroke: 'none' }}
          x="3"
          y="7"
          width="26"
          height="3.5"
        />
        <path d="M2.5 10.5h27" />
      </>
    ),
    knock: () => <Clear d={PLUS_MARK} />,
    badge: () => <path className="wd-s-green" style={MARK} d={PLUS_MARK} />,
  },
  viewArrangeAll: {
    box: 32,
    // two windows stacked, each with a grey title bar
    body: () => (
      <>
        <rect className="wd-f-paper" x="3.5" y="3.5" width="25" height="26" />
        <g className="wd-f-shade" style={{ stroke: 'none' }}>
          <rect x="4" y="4" width="24" height="3.5" />
          <rect x="4" y="17" width="24" height="3.5" />
        </g>
        <path d="M3.5 7.5h25M3.5 16.5h25M3.5 20.5h25" />
      </>
    ),
  },
  viewMergeWindows: {
    box: 32,
    // one window holding two tabs; the front tab opens into the window (the
    // window's top edge is cut away under it)
    body: () => (
      <>
        <path className="wd-f-shade" d="M13.5 9.5v-5h10v5" />
        <rect className="wd-f-paper" x="2.5" y="9.5" width="27" height="19" />
        <path d="M6.5 15.5h19M6.5 19.5h19M6.5 23.5h12" />
      </>
    ),
    knock: () => <rect x="3" y="5" width="9" height="5" />,
    badge: () => (
      <>
        <path d="M2.5 10v-5.5h10v5" />
        <path className="wd-s-blue" d="M2.5 4.5h10" />
      </>
    ),
  },
  viewSplit: {
    box: 32,
    // one window, a grey title bar, a split line across its middle
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="6.5" width="27" height="21" />
        <rect
          className="wd-f-shade"
          style={{ stroke: 'none' }}
          x="3"
          y="7"
          width="26"
          height="3.5"
        />
        <path d="M2.5 10.5h27" />
        <path style={GREY} d="M3 18.5h26" />
      </>
    ),
  },
  viewSwitchWindows: {
    box: 32,
    // two cascaded windows (the front one covers the back one), a blue arrow
    // curling round into the front one, its outline stopping short of it
    body: () => (
      <>
        {/* the back window's outline stops where the front window starts */}
        <path d="M10.5 14.5h-7v-11h21v10" />
        <rect className="wd-f-shade" style={{ stroke: 'none' }} x="4" y="4" width="20" height="3" />
        <path d="M3.5 7.5h21" />
        <rect className="wd-f-paper" x="10.5" y="13.5" width="20" height="16" />
        <rect
          className="wd-f-shade"
          style={{ stroke: 'none' }}
          x="11"
          y="14"
          width="19"
          height="3"
        />
        <path d="M10.5 17.5h20" />
      </>
    ),
    knock: () => <Clear w={1} d={SWITCH_ARROW} />,
    badge: () => <path className="wd-s-blue" d={SWITCH_ARROW} />,
  },
  // ---- View ▸ Appearance ----
  viewDarkPage: {
    box: 32,
    // the full page, a blue crescent moon over its lower-right corner
    body: () => (
      <>
        <Page />
        <path d="M10.5 10.5h11M10.5 13.5h11M10.5 16.5h5" />
      </>
    ),
    knock: () => <Clear solid w={1} d={MOON} />,
    badge: () => <path className="wd-f-blue-soft wd-s-blue" d={MOON} />,
  },

  // ---- Draw ----
  drawEraser: {
    box: 32,
    body: () => (
      <>
        {/* Word's diagonal eraser (lavender end lower left, white body upper
            right) in our proportions - slimmer, rounded corners - over a
            plain erased line instead of Word's squiggle */}
        <g className="wd-s-purple" transform="rotate(-45 15 15)">
          <rect className="wd-f-paper" x="4" y="10.5" width="22" height="9" rx="1.5" />
          <path
            className="wd-f-purple-soft"
            d="M11 10.5H5.5A1.5 1.5 0 0 0 4 12v6a1.5 1.5 0 0 0 1.5 1.5H11z"
          />
        </g>
        <path d="M18.5 27.5h10" />
      </>
    ),
  },
  drawAddPen: {
    box: 32,
    // Word's thin green +, sized to the tab's other glyphs rather than edge
    // to edge (on the pixel grid so its 1px lines stay crisp)
    body: () => (
      <>
        <path className="wd-s-green" d="M16.5 5v23M5 16.5h23" />
      </>
    ),
  },
  drawClear: {
    box: 32,
    // the diagonal eraser (as drawEraser, nearly as large) rubbing out the
    // end of a blue ink stroke in the lower-left corner
    body: () => (
      <>
        <path className="wd-s-blue" d="M2.5 27.5c2-3 3.5-3 5 0s3 3 5 0" />
        <g className="wd-s-purple" transform="rotate(-45 18 13)">
          <rect className="wd-f-paper" x="7" y="8" width="22" height="10" rx="1.5" />
          <path
            className="wd-f-purple-soft"
            d="M13 8H8.5A1.5 1.5 0 0 0 7 9.5v7A1.5 1.5 0 0 0 8.5 18H13z"
          />
        </g>
      </>
    ),
  },
  // Draw (the big pen button): Word's composition - a pen held diagonally,
  // tip down-left, drawing a short ink stroke. Ours: a round-capped barrel
  // with one grip band, a straight cone and a solid nib. The stroke and nib
  // take the active pen's colour while drawing (`accent`), red otherwise.
  // Sized against drawEraser beside it: a 7 x 23 pen to its 9 x 22 block.
  drawPen: {
    box: 32,
    body: (accent) => {
      const ink = accent ? undefined : 'wd-s-red'
      const inkStyle = accent ? { stroke: accent } : undefined
      return (
        <>
          <path className={ink} style={inkStyle} d="M3.5 26.5c2-3 3.5-3 5 0s3 3 5 0" />
          <g transform="translate(16.5 15.5) rotate(45)">
            <path className="wd-f-paper" d="M-3.5 -12a3.5 3.5 0 0 1 7 0v12h-7z" />
            <path d="M-3.5 -4.5h7" />
            <path className="wd-f-paper" d="M-3.5 0 0 7.5 3.5 0z" />
            <path
              className={accent ? undefined : 'wd-f-red'}
              style={accent ? { fill: accent, stroke: 'none' } : { stroke: 'none' }}
              d="M-1.5 4.3h3L0 7.5z"
            />
          </g>
        </>
      )
    },
  },
} satisfies Record<string, Glyph>
