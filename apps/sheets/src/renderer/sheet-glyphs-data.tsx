import type { Glyph } from '@genoffice/ui/word-glyph'
import { Clear, Grid, MARK, Page, Sheet32 } from './sheet-glyph-parts'

/**
 * Excel for Mac's Data / Review glyphs and the Chart Design / Table Design
 * contextual tabs, drawn in the suite's line language (see sheet-glyph-parts
 * for the grid, the page and the worksheet). Badges sit over a corner with
 * `knock` clearing the gap round them.
 */

/** text lines are drawn a step lighter than outlines */
const GREY = { opacity: 0.55 }

/** a grid whose header row takes a fill class (blue for a Table, shade otherwise) */
function HeadGrid({
  x,
  y,
  w,
  h,
  cols,
  rows,
  head,
}: {
  x: number
  y: number
  w: number
  h: number
  cols: number
  rows: number
  head: 'wd-f-blue' | 'wd-f-shade'
}) {
  const cw = w / cols
  const rh = h / rows
  const lines: string[] = []
  for (let c = 1; c < cols; c++) lines.push(`M${x + c * cw} ${y}v${h}`)
  for (let r = 1; r < rows; r++) lines.push(`M${x} ${y + r * rh}h${w}`)
  return (
    <>
      <rect className="wd-f-paper" x={x} y={y} width={w} height={h} />
      <rect className={head} x={x} y={y} width={w} height={rh} style={{ stroke: 'none' }} />
      <path d={`M${x} ${y}h${w}v${h}h${-w}z${lines.join('')}`} />
    </>
  )
}

/** the green refresh badge round (25,25): two arcs, each ending in a hook */
const REFRESH =
  'M20.5 24.5a4.5 4.5 0 0 1 8.4-2.2M29 19.5v3h-3M29.5 25.5a4.5 4.5 0 0 1-8.4 2.2M21 30.5v-3h3'
const REFRESH_W = { strokeWidth: 1.5 }
function RefreshBadge() {
  return <path className="wd-s-green" style={REFRESH_W} d={REFRESH} />
}
const RefreshKnock = () => <circle cx="25" cy="25" r="7" />

/** Docs' padlock badge (reviewProtect): orange shackle, tan body, keyhole */
const LockKnock = () => (
  <>
    <rect x="19.5" y="19.5" width="13" height="13" rx="3.5" />
    <path d="M20.5 22v-4a5.5 5.5 0 0 1 11 0v4z" />
  </>
)
/** the open lock's clearance: the shackle stands higher */
const OpenLockKnock = () => (
  <>
    <rect x="19.5" y="19.5" width="13" height="13" rx="3.5" />
    <path d="M20.5 22v-6.5a5.5 5.5 0 0 1 11 0V22z" />
  </>
)
function LockBody() {
  return (
    <>
      <rect
        className="wd-f-orange-mark"
        style={{ stroke: 'none' }}
        x="21.5"
        y="21.5"
        width="9"
        height="9"
        rx="1.5"
      />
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
  )
}
function LockBadge() {
  return (
    <>
      <path
        className="wd-f-orange-mark"
        style={{ stroke: 'none' }}
        d="M22.5 22v-4a3.5 3.5 0 0 1 7 0v4H28v-4a2 2 0 0 0-4 0v4z"
      />
      <LockBody />
    </>
  )
}
/** the same lock opened: the shackle lifted out of the body on its right leg */
function OpenLockBadge() {
  return (
    <>
      <path
        className="wd-f-orange-mark"
        style={{ stroke: 'none' }}
        d="M29.5 22v-6.5a3.5 3.5 0 0 0-7 0v1.5H24v-1.5a2 2 0 0 1 4 0V22z"
      />
      <LockBody />
    </>
  )
}

/** a workbook: a back sheet whose outline stops at the front sheet, and the front sheet */
function Workbook() {
  return (
    <>
      <path className="wd-f-paper" style={{ stroke: 'none' }} d="M7.5 2.5h21v21h-5v-15h-16z" />
      <rect className="wd-f-shade" style={{ stroke: 'none' }} x="8" y="3" width="20" height="5.5" />
      <path d="M7.5 8.5v-6h21v21h-5M14.5 2.5v6M21.5 2.5v6M23.5 9.5h5M23.5 16.5h5" />
      <Grid x={2.5} y={8.5} w={21} h={21} cols={3} rows={3} header />
    </>
  )
}

/** a small workbook on the 32 grid: a back sheet and a dog-eared ruled front sheet */
function SmallBook({ y }: { y: number }) {
  return (
    <g transform={`translate(0 ${y})`}>
      <rect className="wd-f-paper" x="4.5" y="3.5" width="7" height="8" />
      <path className="wd-f-paper" d="M2.5 5.5h5l2 2v6h-7z" />
      <path d="M7.5 5.5v2h2M5.5 5.5v8M2.5 9.5h7" />
    </g>
  )
}

/** the palette badge of Change Colors, round (25, 9) */
const PALETTE =
  'M25 4.5a4.5 4.5 0 1 0 0 9c.9 0 1.2-.7.8-1.3-.5-.7 0-1.7 1-1.7h1.4a1.5 1.5 0 0 0 1.3-1.5c0-2.5-2-4.5-4.5-4.5z'

/** a pivot grid: shaded header row and shaded label column */
function PivotGrid() {
  return (
    <>
      <rect className="wd-f-paper" x="3.5" y="5.5" width="24" height="21" />
      <path className="wd-f-shade" style={{ stroke: 'none' }} d="M3.5 5.5h24v7h-16v14h-8z" />
      <path d="M3.5 5.5h24v21h-24zM11.5 5.5v21M19.5 5.5v21M3.5 12.5h24M3.5 19.5h24" />
    </>
  )
}

/** the outline group rows: a tall column of rows and the bracket at its left */
function GroupRows() {
  return (
    <>
      <Grid x={13.5} y={3.5} w={14} h={25} cols={1} rows={5} />
      <path d="M9.5 6.5h-3v7M6.5 19.5v6h3" />
    </>
  )
}

/** Docs' pencil (word-icons-review), built upright and turned to lie tip down-left */
const pencilOutline = (end: number, body: number, tip: number) =>
  `M-2 ${-end}h4v${end + body}l-2 ${tip}-2 ${-tip}z`
const PENCIL = { cx: 24, cy: 22, end: 7, body: 6, tip: 4 }
function Pencil() {
  const { cx, cy, end, body, tip } = PENCIL
  return (
    <g transform={`translate(${cx} ${cy}) rotate(45)`}>
      <path className="wd-f-paper" d={pencilOutline(end, body, tip)} />
      <path d={`M-2 ${2.5 - end}h4M-2 ${body}h4`} />
      <path
        style={{ fill: 'currentColor', stroke: 'none' }}
        d={`M-.9 ${body + tip - 2}h1.8L0 ${body + tip}z`}
      />
    </g>
  )
}
function PencilClear() {
  const { cx, cy, end, body, tip } = PENCIL
  return (
    <g transform={`translate(${cx} ${cy}) rotate(45)`}>
      <Clear solid w={1} d={pencilOutline(end, body, tip)} />
    </g>
  )
}

/** a paint brush lying tip down-left: handle, ferrule, blue bristles */
const BRUSH_AT = 'translate(25 21) rotate(45)'
const BRUSH_OUTLINE = 'M-1.2 -7h2.4v7H2v3.5c0 2.5-2 4-2 6.5 0-2.5-2-4-2-6.5V0h.8z'
function Brush() {
  return (
    <g transform={BRUSH_AT}>
      <path className="wd-f-paper" d="M-1.2 -7h2.4v7h-2.4z" />
      <path className="wd-f-paper" d="M-2 0h4v3.5h-4z" />
      <path className="wd-f-blue wd-s-blue" d="M-2 3.5h4c0 2.5-2 4-2 6.5 0-2.5-2-4-2-6.5z" />
    </g>
  )
}

/** Docs' "123" numerals (reviewWordCount) */
const NUMERALS =
  'M12 21l2.5-1.5v10M17.5 21.5a2.4 2.4 0 0 1 4.6 1c0 2.7-4.6 4.5-4.6 7h5M24.5 20.7a2.4 2.4 0 0 1 4.6.8c0 1.5-1 2.3-2.6 2.3 1.8 0 2.9 1 2.9 2.7a2.6 2.6 0 0 1-5 1'

const CSV_ARROW = 'M19.5 19.5l8 8M28 21.5v6.5h-6.5'
const ADV_GEAR_TEETH =
  'M13.8 11.5h1.2M9.2 11.5H8M12.65 13.49l.6 1.04M10.35 13.49l-.6 1.04M10.35 9.51l-.6-1.04M12.65 9.51l.6-1.04'
const BOLT = 'M7 1.5h6l-3 6h4l-8 10 2-7.5H4.5z'
const X_MARK = 'M20.5 20.5l9 9M29.5 20.5l-9 9'
const CHECK = 'M18.5 6l3.5 3.5L29 2.5'
const QUESTION = 'M20.5 19a4 4 0 1 1 6 3.5c-1.5.8-2 1.7-2 3.5'
const QUESTION_DOT = 'M24.5 29.3v.2'
const PLUS = 'M6 3v7M2.5 6.5h7'
const RESIZE_ARROW = 'M20.5 20.5l8 8M28.5 22.5v6h-6'
const KEY = 'M5 -1.5H22v6h-2.5v-3h-1v2.5h-2V1.5H5z'

export const DATA_GLYPHS = {
  // ---- Data ▸ Get & Transform / Queries ----
  pivotRefresh: {
    box: 32,
    body: () => <PivotGrid />,
    knock: () => <RefreshKnock />,
    badge: () => <RefreshBadge />,
  },
  fromTextCsv: {
    box: 32,
    // the page carrying comma-separated values, a blue import arrow over its corner
    body: () => (
      <>
        <Page />
        <path style={GREY} d="M10.5 11.5h3.5M17 11.5h5M10.5 15.5h5M18.5 15.5h3.5M10.5 19.5h3.5" />
        <path d="M15.4 11.5l-.7 1.5M16.9 15.5l-.7 1.5M15.4 19.5l-.7 1.5" />
      </>
    ),
    knock: () => <Clear d={CSV_ARROW} />,
    badge: () => <path className="wd-s-blue" style={MARK} d={CSV_ARROW} />,
  },
  refreshAll: {
    box: 32,
    // two stacked pages (the back one stops at the front one) and the refresh badge
    body: () => (
      <>
        <path className="wd-f-paper" style={{ stroke: 'none' }} d="M4.5 2.5h15v4h-10v17h-5z" />
        <path d="M9.5 23.5h-5v-21h15v4" />
        <path className="wd-f-paper" d="M9.5 6.5h12l5 5v18h-17z" />
        <path d="M21.5 6.5v5h5" />
        <path style={GREY} d="M12.5 11.5h6M12.5 15.5h11M12.5 19.5h6" />
      </>
    ),
    knock: () => <RefreshKnock />,
    badge: () => <RefreshBadge />,
  },
  queriesConnections: {
    box: 16,
    // a sheet window with a pane down its right holding short lines
    body: () => (
      <>
        <rect className="wd-f-paper" x="1.5" y="2.5" width="13" height="11" />
        <path d="M9.5 2.5v11" />
        <path style={GREY} d="M1.5 6.5h8M1.5 10h8M5.5 2.5v11" />
        <path className="wd-s-blue" d="M11 5.5h2" />
        <path d="M11 8h2M11 10.5h2" />
      </>
    ),
  },
  refreshQuery: {
    box: 16,
    // a database cylinder, a small green refresh mark at its lower right
    body: () => (
      <>
        <path className="wd-f-paper" d="M1.5 3.5v9c0 .9 2.2 1.5 5 1.5s5-.6 5-1.5v-9" />
        <ellipse className="wd-f-paper" cx="6.5" cy="3.5" rx="5" ry="1.5" />
      </>
    ),
    knock: () => <circle cx="12" cy="12" r="4.5" />,
    badge: () => (
      <path
        className="wd-s-green"
        style={{ strokeWidth: 1.2 }}
        d="M9.2 12a2.8 2.8 0 0 1 5.1-1.6M14.6 8.6v1.9h-1.9M14.8 12a2.8 2.8 0 0 1-5.1 1.6M9.4 15.4v-1.9h1.9"
      />
    ),
  },
  mergeWorkbooks: {
    box: 32,
    // two small workbooks (a dog-eared sheet over a back sheet) joined by a
    // blue bracket arrow into one larger workbook
    body: () => (
      <>
        <SmallBook y={0} />
        <SmallBook y={15} />
        <path className="wd-s-blue" d="M11.5 8.5h3v15h-3M14.5 16.5h3M15.5 14.5l2 2-2 2" />
        <rect className="wd-f-paper" x="20.5" y="5.5" width="8" height="20" />
        <path className="wd-f-paper" d="M18.5 7.5h5l3 3v17h-8z" />
        <path className="wd-f-shade" style={{ stroke: 'none' }} d="M19 8h4.3l2.7 2.7v1.8h-7z" />
        <path d="M23.5 7.5v3h3M22.5 7.5v20M18.5 12.5h8M18.5 17.5h8M18.5 22.5h8" />
      </>
    ),
  },
  // ---- Data ▸ Sort & Filter ----
  sort: {
    box: 32,
    // "A" over "Z", a blue down arrow, a column of rows at the right
    body: () => (
      <>
        <path d="M3.5 12.5l3-9 3 9M4.6 9.5h3.8M3.5 18.5h6l-6 9h6" />
        <path className="wd-s-blue" d="M13.5 4.5v22.5M10.5 24l3 3.5 3-3.5" />
        <Grid x={18.5} y={3.5} w={10} h={25} cols={1} rows={5} header />
      </>
    ),
  },
  filterAdvanced: {
    box: 16,
    // the funnel, a small blue gear at its lower right
    body: () => <path className="wd-f-paper" d="M1.5 2.5h12l-4.5 5.5v5l-3 2v-7z" />,
    knock: () => <circle cx="11.5" cy="11.5" r="4.6" />,
    badge: () => (
      <g className="wd-s-blue">
        <circle className="wd-f-paper" cx="11.5" cy="11.5" r="2" />
        <path style={{ strokeWidth: 1.4 }} d={ADV_GEAR_TEETH} />
      </g>
    ),
  },
  // ---- Data ▸ Data Tools ----
  textToColumns: {
    box: 32,
    // three text lines, a blue arrow, two columns of cells
    body: () => (
      <>
        <path d="M3.5 9.5h9M3.5 15.5h9M3.5 21.5h9" />
        <path className="wd-s-blue" d="M14.5 15.5h4.5M16.5 13l2.5 2.5-2.5 2.5" />
        <Grid x={20.5} y={5.5} w={3} h={21} cols={1} rows={3} />
        <Grid x={25.5} y={5.5} w={3} h={21} cols={1} rows={3} />
      </>
    ),
  },
  flashFill: {
    box: 32,
    // a grid filling its right column in blue, an orange bolt at its upper left
    body: () => (
      <>
        <Grid x={5.5} y={5.5} w={24} h={21} cols={3} rows={3} header />
        <g className="wd-f-blue" style={{ stroke: 'none' }}>
          <rect x="22" y="13" width="7" height="6" />
          <rect x="22" y="20" width="7" height="6" />
        </g>
      </>
    ),
    knock: () => <Clear solid w={1} d={BOLT} />,
    badge: () => <path className="wd-f-orange" d={BOLT} />,
  },
  removeDuplicates: {
    box: 32,
    // a grid with one blue row, a red × at its lower right
    body: () => (
      <>
        <Sheet32 header />
        <g className="wd-f-blue" style={{ stroke: 'none' }}>
          <rect x="4" y="13" width="7" height="6" />
          <rect x="12" y="13" width="7" height="6" />
          <rect x="20" y="13" width="7" height="6" />
        </g>
      </>
    ),
    knock: () => <Clear d={X_MARK} />,
    badge: () => <path className="wd-s-red" style={MARK} d={X_MARK} />,
  },
  highlightDuplicates: {
    box: 32,
    // a grid with matching blue rows and a red highlight over the repeated value
    body: () => (
      <>
        <Sheet32 header />
        <g className="wd-f-red" style={{ stroke: 'none', opacity: 0.5 }}>
          <rect x="12" y="13" width="7" height="6" />
          <rect x="12" y="20" width="7" height="6" />
        </g>
        <g className="wd-f-blue" style={{ stroke: 'none' }}>
          <rect x="4" y="13" width="7" height="6" />
          <rect x="20" y="13" width="7" height="6" />
        </g>
      </>
    ),
    knock: () => <Clear solid w={1} d={X_MARK} />,
    badge: () => <path className="wd-s-red" style={MARK} d={X_MARK} />,
  },
  dataCompare: {
    box: 32,
    // two columns side by side, the mismatching row highlighted red
    body: () => (
      <>
        <Sheet32 header />
        <g className="wd-f-red" style={{ stroke: 'none', opacity: 0.5 }}>
          <rect x="4" y="20" width="7" height="6" />
          <rect x="20" y="13" width="7" height="6" />
        </g>
      </>
    ),
    knock: () => <Clear solid w={1} d={BOLT} />,
    badge: () => <path className="wd-f-orange" d={BOLT} />,
  },
  dataValidation: {
    box: 32,
    // two entry boxes and a line between: a green check on the top one, a red
    // no-entry ring on the bottom one
    body: () => (
      <>
        <rect className="wd-f-paper" x="3.5" y="4.5" width="19" height="6" />
        <path style={GREY} d="M3.5 15.5h18" />
        <rect className="wd-f-paper" x="3.5" y="20.5" width="19" height="6" />
      </>
    ),
    knock: () => (
      <>
        <Clear d={CHECK} />
        <circle cx="24.5" cy="24.5" r="7" />
      </>
    ),
    badge: () => (
      <>
        <path className="wd-s-green" style={MARK} d={CHECK} />
        <g className="wd-s-red" style={{ strokeWidth: 1.5 }}>
          <circle cx="24.5" cy="24.5" r="4.8" />
          <path d="M21.1 21.1l6.8 6.8" />
        </g>
      </>
    ),
  },
  consolidate: {
    box: 32,
    // two small sheets feeding a blue arrow into a larger sheet
    body: () => (
      <>
        <Grid x={2.5} y={3.5} w={8} h={8} cols={2} rows={2} />
        <Grid x={2.5} y={20.5} w={8} h={8} cols={2} rows={2} />
        <path className="wd-s-blue" d="M10.5 7.5h3.5v17h-3.5M14 16.5h3M14.5 14l2.5 2.5-2.5 2.5" />
        <Grid x={18.5} y={6.5} w={10} h={20} cols={2} rows={4} header />
      </>
    ),
  },
  whatIf: {
    box: 32,
    // the sheet, a blue "?" over its lower-right corner
    body: () => <Sheet32 header />,
    knock: () => (
      <>
        <Clear d={QUESTION} />
        <Clear w={2.4} d={QUESTION_DOT} />
      </>
    ),
    badge: () => (
      <g className="wd-s-blue">
        <path style={MARK} d={QUESTION} />
        <path style={{ strokeWidth: 2.4 }} d={QUESTION_DOT} />
      </g>
    ),
  },
  // ---- Data ▸ Outline ----
  group: {
    box: 32,
    // rows held by a bracket, a blue + box on the bracket
    body: () => (
      <>
        <GroupRows />
        <rect className="wd-f-paper wd-s-blue" x="3.5" y="13.5" width="6" height="6" />
        <path className="wd-s-blue" d="M6.5 15v3M5 16.5h3" />
      </>
    ),
  },
  ungroup: {
    box: 32,
    // the same rows and bracket, a red × box on the bracket
    body: () => (
      <>
        <GroupRows />
        <rect className="wd-f-paper wd-s-red" x="3.5" y="13.5" width="6" height="6" />
        <path className="wd-s-red" d="M5 15l3 3M8 15l-3 3" />
      </>
    ),
  },
  subtotal: {
    box: 32,
    // a grid with a shaded total row, blue + boxes down its left
    body: () => (
      <>
        <rect className="wd-f-paper" x="10.5" y="3.5" width="18" height="25" />
        <rect
          className="wd-f-shade"
          style={{ stroke: 'none' }}
          x="10.5"
          y="23.5"
          width="18"
          height="5"
        />
        <path d="M10.5 3.5h18v25h-18zM16.5 3.5v25M22.5 3.5v25M10.5 8.5h18M10.5 13.5h18M10.5 18.5h18M10.5 23.5h18" />
        <g className="wd-s-blue">
          <rect className="wd-f-paper" x="2.5" y="8.5" width="6" height="6" />
          <rect className="wd-f-paper" x="2.5" y="18.5" width="6" height="6" />
          <path d="M5.5 10v3M4 11.5h3M5.5 20v3M4 21.5h3" />
        </g>
      </>
    ),
  },

  // ---- Review ----
  workbookStats: {
    box: 32,
    // the sheet, a blue "123" set into its lower right
    body: () => <Sheet32 header />,
    knock: () => <Clear w={1} d={NUMERALS} />,
    badge: () => <path className="wd-s-blue" d={NUMERALS} />,
  },
  spellAsYouType: {
    box: 32,
    // "abc" with a red wavy underline
    body: () => (
      <>
        <path
          transform="translate(0 4)"
          d="M11 8.5v7M11 12a3 3.5 0 1 1-6 0 3 3.5 0 1 1 6 0M13.5 4v11.5M20 12a3 3.5 0 1 1-6.5 0 3 3.5 0 1 1 6.5 0M27.5 9.6a3 3.5 0 1 0 0 4.8"
        />
        <path className="wd-s-red" d="M4.5 25.5q1.5-2.5 3 0t3 0t3 0t3 0t3 0t3 0t3 0t3 0" />
      </>
    ),
  },
  note: {
    box: 32,
    // a sticky note, its lower-right corner folded up
    body: () => (
      <>
        <path className="wd-f-paper" d="M4.5 4.5h23v15l-8 8h-15z" />
        <path className="wd-f-shade" d="M19.5 27.5v-8h8z" />
      </>
    ),
  },
  protectSheet: {
    box: 32,
    body: () => <Sheet32 header />,
    knock: () => <LockKnock />,
    badge: () => <LockBadge />,
  },
  unprotectSheet: {
    box: 32,
    body: () => <Sheet32 header />,
    knock: () => <OpenLockKnock />,
    badge: () => <OpenLockBadge />,
  },
  protectWorkbook: {
    box: 32,
    body: () => <Workbook />,
    knock: () => <LockKnock />,
    badge: () => <LockBadge />,
  },
  unprotectWorkbook: {
    box: 32,
    body: () => <Workbook />,
    knock: () => <OpenLockKnock />,
    badge: () => <OpenLockBadge />,
  },
  changePassword: {
    box: 32,
    // a tan key lying diagonally, ring at the lower left, teeth down-right
    body: () => (
      <g transform="translate(10.5 21.5) rotate(-45)">
        <path className="wd-f-tan" d={KEY} />
        <circle className="wd-f-tan" cx="0" cy="0" r="6.5" />
      </g>
    ),
    knock: () => <circle cx="10.5" cy="21.5" r="2" />,
  },
  allowEditRanges: {
    box: 32,
    // the sheet with a blue range, a pencil over its lower-right corner
    body: () => (
      <>
        <Sheet32 header />
        <rect
          className="wd-f-blue-light"
          style={{ stroke: 'none' }}
          x="4"
          y="13"
          width="15"
          height="6"
        />
        <path className="wd-s-blue-fill" style={{ strokeWidth: 1.5 }} d="M3.5 12.5h16v7h-16z" />
      </>
    ),
    knock: () => <PencilClear />,
    badge: () => <Pencil />,
  },

  // ---- Chart Design ----
  addChartElement: {
    box: 32,
    // Docs' column chart, a green + at its upper left
    body: () => (
      <>
        <rect className="wd-f-shade" x="4.5" y="15.5" width="6" height="12" />
        <rect className="wd-f-blue wd-s-blue" x="13" y="5.5" width="6" height="22" />
        <rect className="wd-f-blue-light" x="21.5" y="10.5" width="6" height="17" />
        <path d="M2.5 27.5h27" />
      </>
    ),
    knock: () => <path style={{ strokeWidth: 5 }} d={PLUS} />,
    badge: () => <path className="wd-s-green" style={{ strokeWidth: 2 }} d={PLUS} />,
  },
  chartColors: {
    box: 32,
    // a column chart whose three bars each take a different colour, a palette
    // at its upper right
    body: () => (
      <>
        <rect className="wd-f-blue" x="4.5" y="13.5" width="5" height="14" />
        <rect className="wd-f-orange" x="11.5" y="6.5" width="5" height="21" />
        <rect className="wd-f-pink" x="18.5" y="17.5" width="5" height="10" />
        <path d="M2.5 27.5h27" />
      </>
    ),
    knock: () => <Clear solid w={1} d={PALETTE} />,
    badge: () => (
      <>
        <path className="wd-f-paper" d={PALETTE} />
        <g style={{ fill: 'currentColor', stroke: 'none' }}>
          <circle cx="22.9" cy="7.4" r=".8" />
          <circle cx="25.6" cy="6.6" r=".8" />
          <circle cx="22.7" cy="10.3" r=".8" />
        </g>
      </>
    ),
  },
  quickLayout: {
    box: 32,
    // a chart frame in tiles: title bar, plot of columns, legend strip
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="3.5" width="27" height="25" />
        <path d="M2.5 9.5h27" />
        <path className="wd-s-blue" d="M10.5 6.5h11" />
        <rect style={GREY} x="5.5" y="12.5" width="16" height="13" />
        <rect
          className="wd-f-shade"
          style={{ stroke: 'none' }}
          x="8"
          y="19"
          width="3"
          height="6.5"
        />
        <rect
          className="wd-f-blue"
          style={{ stroke: 'none' }}
          x="12.5"
          y="15"
          width="3"
          height="10.5"
        />
        <rect
          className="wd-f-blue-light"
          style={{ stroke: 'none' }}
          x="17"
          y="18"
          width="3"
          height="7.5"
        />
        <rect style={GREY} x="23.5" y="12.5" width="3" height="13" />
        <g style={{ stroke: 'none' }}>
          <rect className="wd-f-shade" x="24" y="14.5" width="2" height="2" />
          <rect className="wd-f-blue" x="24" y="18" width="2" height="2" />
          <rect className="wd-f-blue-light" x="24" y="21.5" width="2" height="2" />
        </g>
      </>
    ),
  },
  selectData: {
    box: 32,
    // a small data grid, a column chart lying over its lower right
    body: () => <Grid x={2.5} y={3.5} w={15} h={18} cols={3} rows={3} header />,
    knock: () => <rect x="12.5" y="10.5" width="19" height="19" />,
    badge: () => (
      <>
        <rect className="wd-f-paper" x="14.5" y="12.5" width="15" height="16" />
        <rect
          className="wd-f-shade"
          style={{ stroke: 'none' }}
          x="17"
          y="19"
          width="3"
          height="6.5"
        />
        <rect
          className="wd-f-blue"
          style={{ stroke: 'none' }}
          x="21"
          y="15"
          width="3"
          height="10.5"
        />
        <rect
          className="wd-f-blue-light"
          style={{ stroke: 'none' }}
          x="25"
          y="18"
          width="2.5"
          height="7.5"
        />
        <path d="M16.5 25.5h11" />
      </>
    ),
  },
  formatPane: {
    box: 32,
    // a window with a pane at its right, a paint brush over the pane
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="4.5" width="27" height="23" />
        <rect
          className="wd-f-shade"
          style={{ stroke: 'none' }}
          x="3"
          y="5"
          width="26"
          height="3.5"
        />
        <path d="M2.5 8.5h27M18.5 8.5v19" />
        <path style={GREY} d="M21.5 11.5h5M21.5 14.5h5M5.5 12.5h10M5.5 16.5h10M5.5 20.5h7" />
      </>
    ),
    knock: () => (
      <g transform={BRUSH_AT}>
        <Clear solid w={1} d={BRUSH_OUTLINE} />
      </g>
    ),
    badge: () => <Brush />,
  },

  // ---- Table Design ----
  resizeTable: {
    box: 32,
    // a table (blue header), a blue resize arrow out of its lower-right corner
    body: () => <HeadGrid x={3.5} y={3.5} w={21} h={21} cols={3} rows={3} head="wd-f-blue" />,
    knock: () => <Clear d={RESIZE_ARROW} />,
    badge: () => <path className="wd-s-blue" style={MARK} d={RESIZE_ARROW} />,
  },
  convertToRange: {
    box: 32,
    // a table (blue header) handed by a blue arrow to a plain grid
    body: () => (
      <>
        <HeadGrid x={2.5} y={3.5} w={12} h={12} cols={2} rows={3} head="wd-f-blue" />
        <path className="wd-s-blue" d="M8.5 18.5v6h5.5M11.5 22l2.5 2.5-2.5 2.5" />
        <Grid x={17.5} y={16.5} w={12} h={12} cols={2} rows={3} />
      </>
    ),
  },
} satisfies Record<string, Glyph>
