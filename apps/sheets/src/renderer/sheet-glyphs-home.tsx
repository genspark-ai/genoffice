import type { ReactNode } from 'react'
import type { Glyph } from '@genoffice/ui/word-glyph'
import { Clear, MARK, Page } from './sheet-glyph-parts'

/**
 * Sheets ribbon glyphs for the Home, Insert and Page Layout tabs: Excel for
 * Mac's compositions drawn in the suite's line language (see
 * sheet-glyph-parts.tsx and @genoffice/ui/word-glyph).
 */

/** a cell fill under the grid lines: [column, row, fill class] */
type CellFill = [number, number, string]

/**
 * A worksheet grid like the shared `Grid`, with some cells tinted: paper,
 * then the fills, then the rules on top so every cell edge stays one line.
 */
function Cells({
  x,
  y,
  w,
  h,
  cols,
  rows,
  fills = [],
}: {
  x: number
  y: number
  w: number
  h: number
  cols: number
  rows: number
  fills?: CellFill[]
}) {
  const cw = w / cols
  const rh = h / rows
  const lines: string[] = []
  for (let c = 1; c < cols; c++) lines.push(`M${x + c * cw} ${y}v${h}`)
  for (let r = 1; r < rows; r++) lines.push(`M${x} ${y + r * rh}h${w}`)
  return (
    <>
      <rect className="wd-f-paper" x={x} y={y} width={w} height={h} />
      {fills.map(([c, r, cls]) => (
        <rect
          key={`${c}-${r}`}
          className={cls}
          x={x + c * cw}
          y={y + r * rh}
          width={cw}
          height={rh}
          style={{ stroke: 'none' }}
        />
      ))}
      <path d={`M${x} ${y}h${w}v${h}h${-w}z${lines.join('')}`} />
    </>
  )
}

/** Excel's pivot grid: a shaded field row and field column round an open body */
function PivotGrid({ arrow = true }: { arrow?: boolean }) {
  return (
    <>
      <rect className="wd-f-paper" x="3.5" y="4.5" width="24" height="24" />
      <path className="wd-f-shade" style={{ stroke: 'none' }} d="M3.5 4.5h24v6h-18v18h-6z" />
      <path d="M3.5 4.5h24v24h-24zM3.5 10.5h24M9.5 4.5v24M15.5 4.5v6M21.5 4.5v6M3.5 16.5h6M3.5 22.5h6" />
      {arrow && (
        <path
          className="wd-s-blue"
          style={{ strokeWidth: 1.5 }}
          d="M13.5 14.5h6a4 4 0 0 1 4 4v6M15.5 12.5l-2 2 2 2M21.5 22.5l2 2 2-2"
        />
      )}
    </>
  )
}

/** the paintbrush laid over a corner (Docs' Styles Pane brush) */
const BRUSH_HANDLE = 'M18.9 22.9 27.4 14.4a1.5 1.5 0 0 1 2.1 2.1L21 25z'
const BRUSH_HEAD = 'M18.9 22.9 21 25c0 2.5-3 4.5-7.5 4.5 0-4 2-6.6 5.4-6.6z'
const brushKnock = () => (
  <g style={{ strokeWidth: 3 }}>
    <path d={BRUSH_HANDLE} />
    <path d={BRUSH_HEAD} />
  </g>
)
const brushBadge = () => (
  <>
    <path className="wd-f-paper" d={BRUSH_HANDLE} />
    <path className="wd-f-blue-light wd-s-blue" d={BRUSH_HEAD} />
  </>
)

/** a funnel (Sort & Filter, Slicer) on the 32 grid, its top at (x, y) */
function funnel(x: number, y: number) {
  return `M${x} ${y}h10l-4 5v5l-2-1.5v-3.5z`
}

/** a small diagonal pencil, tip at the lower left, as a corner badge */
function pencil(kind: 'knock' | 'badge'): ReactNode {
  const shape = 'M0 0 3.5 -1.75h10v3.5h-10z'
  return (
    <g transform="translate(17.5 28.5) rotate(-45)">
      {kind === 'knock' ? (
        <path style={{ strokeWidth: 4 }} d={shape} />
      ) : (
        <>
          <path className="wd-f-blue-light wd-s-blue" d={shape} />
          <path className="wd-s-blue" d="M3.5 -1.75v3.5M11 -1.75v3.5" />
        </>
      )}
    </g>
  )
}

/** a 16-grid page small enough to leave room for an arrow beside it */
const MINI_PAGE_W = 'M4.5 1.5h5l2 2v6h-7z'
const MINI_FOLD_W = 'M9.5 1.5v2h2'
const MINI_PAGE_H = 'M1.5 1.5h6l2 2v11h-8z'
const MINI_FOLD_H = 'M7.5 1.5v2h2'

export const HOME_GLYPHS = {
  // ---- Home ----
  lineColor: {
    box: 16,
    // a pencil lying diagonally, tip down-left, over the colour bar; its ink
    // spans the same 1.5-11.5 band as Font Color's A
    body: (accent) => (
      <>
        <path className="wd-f-paper" d="M5.5 7.5 11.5 1.5l3 3-6 6z" />
        <path d="M5.5 7.5 3.5 11.5l5-1M10 3l3 3" />
        <path style={{ fill: 'currentColor' }} d="M4.2 10.1 3.5 11.5l1.4-.4z" />
        <rect
          x="1"
          y="13"
          width="14"
          height="3"
          style={
            accent
              ? { fill: accent, stroke: 'none' }
              : { fill: 'var(--wd-ico-bar)', stroke: 'none' }
          }
        />
      </>
    ),
  },
  percent: {
    box: 16,
    body: () => (
      <>
        <circle cx="4.5" cy="4.5" r="2" />
        <circle cx="11.5" cy="11.5" r="2" />
        <path d="M12.5 2.5 3.5 13.5" />
      </>
    ),
  },
  commaStyle: {
    box: 16,
    // Excel's Comma Style: one large bold comma
    body: () => (
      <path
        style={{ fill: 'currentColor', stroke: 'none' }}
        d="M8 2.5a3.25 3.25 0 0 1 3.25 3.5c0 3.6-2.1 6.6-5.3 8.3l-.7-1c1.6-1.1 2.6-2.5 2.9-3.9A3.25 3.25 0 0 1 8 2.5z"
      />
    ),
  },
  condFormat: {
    box: 32,
    body: () => (
      <Cells
        x={3.5}
        y={4.5}
        w={24}
        h={24}
        cols={4}
        rows={4}
        fills={[
          [2, 1, 'wd-f-red-fill'],
          [1, 3, 'wd-f-red-fill'],
          [0, 2, 'wd-f-blue-soft'],
          [3, 0, 'wd-f-blue-soft'],
          [3, 2, 'wd-f-blue-soft'],
        ]}
      />
    ),
  },
  formatAsTable: {
    box: 32,
    body: () => (
      <Cells
        x={3.5}
        y={4.5}
        w={24}
        h={24}
        cols={3}
        rows={4}
        fills={[
          [0, 0, 'wd-f-blue'],
          [1, 0, 'wd-f-blue'],
          [2, 0, 'wd-f-blue'],
        ]}
      />
    ),
    knock: brushKnock,
    badge: brushBadge,
  },
  cellStyles: {
    box: 32,
    // three cell swatches in different style tints, the brush over the last
    body: () => (
      <>
        <rect className="wd-f-blue-soft" x="3.5" y="3.5" width="21" height="6" />
        <rect className="wd-f-tan" x="3.5" y="12.5" width="21" height="6" />
        <rect className="wd-f-pink" x="3.5" y="21.5" width="21" height="6" />
      </>
    ),
    knock: brushKnock,
    badge: brushBadge,
  },
  insertCells: {
    box: 32,
    body: () => (
      <Cells
        x={7.5}
        y={5.5}
        w={21}
        h={21}
        cols={3}
        rows={3}
        fills={[
          [1, 1, 'wd-f-blue-light'],
          [2, 1, 'wd-f-blue-light'],
        ]}
      />
    ),
    knock: () => <Clear d="M2.5 16h13M12 12.5l3.5 3.5-3.5 3.5" />,
    badge: () => <path className="wd-s-blue" style={MARK} d="M2.5 16h13M12 12.5l3.5 3.5-3.5 3.5" />,
  },
  deleteCells: {
    box: 32,
    body: () => (
      <Cells x={3.5} y={5.5} w={21} h={21} cols={3} rows={3} fills={[[1, 1, 'wd-f-blue-light']]} />
    ),
    knock: () => <Clear d="M21.5 12.5l7 7M28.5 12.5l-7 7" />,
    badge: () => <path className="wd-s-red" style={MARK} d="M21.5 12.5l7 7M28.5 12.5l-7 7" />,
  },
  formatCells: {
    box: 32,
    body: () => (
      <>
        <path className="wd-s-blue" d="M11.5 4.5h8M11.5 3v3M19.5 3v3" />
        <Cells
          x={3.5}
          y={8.5}
          w={24}
          h={18}
          cols={3}
          rows={3}
          fills={[[1, 1, 'wd-f-blue-light']]}
        />
      </>
    ),
  },
  fill: {
    box: 16,
    // a down arrow filling a cell
    body: () => (
      <>
        <rect className="wd-f-paper" x="1.5" y="1.5" width="12" height="12" />
        <path className="wd-s-blue" d="M7.5 4v7M4.5 8l3 3 3-3" />
      </>
    ),
  },
  clear: {
    box: 16,
    // Docs' diagonal eraser: lavender rubber end lower left, paper body
    body: () => (
      <g className="wd-s-purple" transform="rotate(-45 8 8)">
        <rect className="wd-f-paper" x="1.5" y="5" width="13" height="6" rx="1" />
        <path className="wd-f-purple-soft" d="M5.5 5h-3a1 1 0 0 0-1 1v4a1 1 0 0 0 1 1h3z" />
      </g>
    ),
  },
  sortFilter: {
    box: 32,
    body: () => (
      <>
        <path className="wd-s-blue" d="M3.5 13.5 7 3.5l3.5 10M4.7 10h4.6" />
        <path d="M3.5 17.5h7l-7 10h7" />
        <path d="M14.5 4.5v22M12 24l2.5 2.5L17 24" />
        <path className="wd-f-paper" d={funnel(18.5, 7.5)} />
      </>
    ),
  },

  // ---- Insert ----
  pivotTable: {
    box: 32,
    body: () => <PivotGrid />,
  },
  pivotEdit: {
    box: 32,
    body: () => <PivotGrid />,
    knock: () => pencil('knock'),
    badge: () => pencil('badge'),
  },
  checkbox: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper" x="4.5" y="4.5" width="23" height="23" rx="1" />
        <path className="wd-s-green" style={MARK} d="M9.5 16.5l4.5 4.5 9-10" />
      </>
    ),
  },
  recommendedCharts: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-shade" x="3.5" y="15.5" width="5" height="12" />
        <rect className="wd-f-blue wd-s-blue" x="10.5" y="8.5" width="5" height="19" />
        <rect className="wd-f-blue-light" x="17.5" y="18.5" width="5" height="9" />
        <path d="M2.5 27.5h24" />
        <path
          className="wd-s-blue"
          style={{ strokeWidth: 1.5 }}
          d="M21.5 6.5a3.25 3.25 0 1 1 4.6 3c-1 .5-1.6 1.1-1.6 2.2v1.3M24.5 15.8v.2"
        />
      </>
    ),
  },
  chartBar: {
    box: 16,
    body: () => (
      <>
        <rect className="wd-f-shade" x="2.5" y="2.5" width="8" height="3" />
        <rect className="wd-f-blue wd-s-blue" x="2.5" y="6.5" width="11" height="3" />
        <rect className="wd-f-shade" x="2.5" y="10.5" width="6" height="3" />
        <path d="M2.5 1.5v13" />
      </>
    ),
  },
  chartArea: {
    box: 16,
    body: () => (
      <>
        <path
          className="wd-f-blue-soft"
          style={{ stroke: 'none' }}
          d="M1.5 13.5v-5l4-4 3.5 3.5 5.5-5.5v11z"
        />
        <path className="wd-s-blue" d="M1.5 8.5l4-4 3.5 3.5 5.5-5.5" />
        <path d="M1.5 13.5h13" />
      </>
    ),
  },
  chartRadar: {
    box: 16,
    body: () => (
      <>
        <path className="wd-f-paper" d="M8 1.5 13.6 4.75v6.5L8 14.5l-5.6-3.25v-6.5z" />
        <path style={{ strokeWidth: 0.6 }} d="M8 1.5v13M2.4 4.75l11.2 6.5M13.6 4.75l-11.2 6.5" />
        <path className="wd-f-blue-soft wd-s-blue" d="M8 4 11.5 6 12 10.5 8 11.5 4.5 10 5 6z" />
      </>
    ),
  },
  chartDoughnut: {
    box: 16,
    body: () => (
      <>
        <path
          className="wd-f-paper"
          fillRule="evenodd"
          style={{ stroke: 'none' }}
          d="M8 1.5a6.5 6.5 0 1 1 0 13 6.5 6.5 0 0 1 0-13zm0 4a2.5 2.5 0 1 0 0 5 2.5 2.5 0 0 0 0-5z"
        />
        <path
          className="wd-f-blue"
          style={{ stroke: 'none' }}
          d="M8 1.5A6.5 6.5 0 0 1 13.63 11.25L10.17 9.25A2.5 2.5 0 0 0 8 5.5z"
        />
        <circle cx="8" cy="8" r="6.5" />
        <circle cx="8" cy="8" r="2.5" />
        <path d="M8 1.5v4M13.63 11.25l-3.46-2" />
      </>
    ),
  },
  chartCombo: {
    box: 16,
    body: () => (
      <>
        <rect className="wd-f-shade" x="2.5" y="8.5" width="3" height="5" />
        <rect className="wd-f-blue wd-s-blue" x="6.5" y="5.5" width="3" height="8" />
        <rect className="wd-f-shade" x="10.5" y="9.5" width="3" height="4" />
        <path d="M1.5 13.5h13" />
        <path d="M1.5 6.5l5-3 4 2.5 4-3.5" />
      </>
    ),
  },
  chartStacked: {
    box: 16,
    body: () => (
      <>
        <rect className="wd-f-shade" x="3.5" y="4.5" width="4" height="4" />
        <rect className="wd-f-blue wd-s-blue" x="3.5" y="8.5" width="4" height="5" />
        <rect className="wd-f-shade" x="9.5" y="2.5" width="4" height="7" />
        <rect className="wd-f-blue wd-s-blue" x="9.5" y="9.5" width="4" height="4" />
        <path d="M1.5 13.5h13" />
      </>
    ),
  },
  pivotChart: {
    box: 32,
    // a small pivot grid with a column chart over its lower right
    body: () => (
      <>
        <rect className="wd-f-paper" x="3.5" y="3.5" width="18" height="18" />
        <path className="wd-f-shade" style={{ stroke: 'none' }} d="M3.5 3.5h18v5h-13v13h-5z" />
        <path d="M3.5 3.5h18v18h-18zM3.5 8.5h18M8.5 3.5v18M15 3.5v5M3.5 15h5" />
      </>
    ),
    knock: () => (
      <>
        <rect x="13.5" y="18.5" width="8" height="12" />
        <rect x="18.5" y="13.5" width="8" height="17" />
        <rect x="23.5" y="16.5" width="7" height="14" />
      </>
    ),
    badge: () => (
      <>
        <rect className="wd-f-shade" x="15.5" y="20.5" width="4" height="8" />
        <rect className="wd-f-blue wd-s-blue" x="20.5" y="15.5" width="4" height="13" />
        <rect className="wd-f-blue-light" x="25.5" y="18.5" width="3" height="10" />
      </>
    ),
  },
  sparklines: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="9.5" width="27" height="13" />
        <path d="M11.5 9.5v13M20.5 9.5v13" />
        <path
          className="wd-s-blue"
          style={{ strokeWidth: 1.3 }}
          d="M4.5 18.5l3-5 3 3.5 3-5 3 7 3-5 3 3 3-5 2.5 4"
        />
      </>
    ),
  },
  slicer: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper" x="4.5" y="3.5" width="20" height="25" />
        <rect
          className="wd-f-shade"
          x="4.5"
          y="3.5"
          width="20"
          height="4"
          style={{ stroke: 'none' }}
        />
        <path d="M4.5 3.5h20v25h-20zM4.5 7.5h20" />
        <rect className="wd-f-blue wd-s-blue" x="7.5" y="10.5" width="14" height="4" />
        <rect className="wd-f-paper" x="7.5" y="16.5" width="14" height="4" />
        <rect className="wd-f-paper" x="7.5" y="22.5" width="14" height="4" />
      </>
    ),
    knock: () => <Clear solid w={1} d={funnel(19.5, 18.5)} />,
    badge: () => <path className="wd-f-paper" d={funnel(19.5, 18.5)} />,
  },
  timeline: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="7.5" width="27" height="17" />
        <path d="M4.5 13.5h23M6.5 11v2.5M11.5 11v2.5M16.5 11v2.5M21.5 11v2.5M26.5 11v2.5" />
        <path style={{ strokeWidth: 0.6 }} d="M4.5 18.5h23" />
        <rect className="wd-f-blue wd-s-blue" x="9.5" y="16.5" width="10" height="4" />
      </>
    ),
  },
  // (Header & Footer is the suite's `headerFooter`, @genoffice/ui/office-glyphs,
  // shared with Slides)

  // ---- Page Layout ----
  printArea: {
    box: 32,
    body: () => (
      <>
        <Page />
        <rect
          className="wd-s-blue"
          style={{ strokeDasharray: '2 1.5' }}
          x="9.5"
          y="11.5"
          width="12"
          height="13"
        />
      </>
    ),
  },
  printTitles: {
    box: 32,
    body: () => (
      <Cells
        x={3.5}
        y={4.5}
        w={24}
        h={21}
        cols={3}
        rows={3}
        fills={[
          [0, 0, 'wd-f-blue'],
          [1, 0, 'wd-f-blue'],
          [2, 0, 'wd-f-blue'],
        ]}
      />
    ),
    knock: () => (
      <>
        <rect x="18.5" y="16.5" width="10" height="6" />
        <rect x="15.5" y="19.5" width="16" height="12" />
      </>
    ),
    badge: () => (
      <>
        <rect className="wd-f-paper" x="20.5" y="18.5" width="6" height="3" />
        <rect className="wd-f-paper" x="17.5" y="21.5" width="12" height="6" rx="1" />
        <rect className="wd-f-paper" x="20.5" y="25.5" width="6" height="4" />
      </>
    ),
  },
  fitWidth: {
    box: 16,
    body: () => (
      <>
        <path className="wd-f-paper" d={MINI_PAGE_W} />
        <path d={MINI_FOLD_W} />
        <path className="wd-s-blue" d="M1.5 13.5h13M3.5 11.5l-2 2 2 2M12.5 11.5l2 2-2 2" />
      </>
    ),
  },
  fitHeight: {
    box: 16,
    body: () => (
      <>
        <path className="wd-f-paper" d={MINI_PAGE_H} />
        <path d={MINI_FOLD_H} />
        <path className="wd-s-blue" d="M13.5 1.5v13M11.5 3.5l2-2 2 2M11.5 12.5l2 2 2-2" />
      </>
    ),
  },
} satisfies Record<string, Glyph>
