import type { ReactElement, ReactNode } from 'react'
import { WordGlyph, type Glyph } from '@genoffice/ui/word-glyph'
import { SheetIcon, type SheetIconName } from './sheet-icons'

/**
 * Glyphs for the rows of the ribbon's dropdown menus, on the 16 unit grid they
 * are shown at. A command the suite already draws borrows that drawing by name
 * (see MenuIcon); the ones here are the sheet's own.
 */

const row = (body: ReactNode, over?: ReactNode, clear?: ReactNode): Glyph => ({
  box: 16,
  body: () => body,
  ...(over ? { badge: () => over } : {}),
  ...(clear ? { knock: () => clear } : {}),
})
const blue = (d: string) => <path className="wd-s-blue" d={d} />
const paper = (d: string) => <path className="wd-f-paper" d={d} />
const NO_LINE = { stroke: 'none' }

/** the same drawing with rows and columns swapped */
const transposed = (body: ReactNode) => <g transform="matrix(0 1 1 0 0 0)">{body}</g>

// ---- corner badges: a clear square, then the mark ----
const CORNER = <rect x="9" y="9" width="7" height="7" />
const added = (body: ReactNode) =>
  row(body, <path className="wd-s-green" d="M12.5 10v5M10 12.5h5" />, CORNER)
const removed = (body: ReactNode) =>
  row(body, <path className="wd-s-red" d="M10.5 10.5l4 4M14.5 10.5l-4 4" />, CORNER)
const ERASER = 'M7.5 12.5 12 8l2.5 2.5L10 15z'
const erased = (body: ReactNode) =>
  row(
    body,
    <>
      <path className="wd-f-paper wd-s-purple" d={ERASER} />
      <path className="wd-f-purple-soft wd-s-purple" d="M7.5 12.5 9 11l2.5 2.5L10 15z" />
    </>,
    <path style={{ strokeWidth: 3 }} d={ERASER} />,
  )

// ---- a sheet of 3 x 3 cells with some of them tinted ----
type Part = 'cell' | 'row' | 'column' | 'top' | 'left' | 'bottom' | 'right'
const PARTS: Record<Part, [number, number, number, number]> = {
  cell: [5.5, 5.5, 4, 4],
  row: [1.5, 5.5, 12, 4],
  column: [5.5, 1.5, 4, 12],
  top: [1.5, 1.5, 12, 4],
  left: [1.5, 1.5, 4, 12],
  bottom: [1.5, 9.5, 12, 4],
  right: [9.5, 1.5, 4, 12],
}
const sheet = (parts: Part[], fill = 'wd-f-blue-light', lines?: ReactNode) => (
  <>
    {paper('M1.5 1.5h12v12h-12z')}
    {parts.map((part) => {
      const [x, y, width, height] = PARTS[part]
      return (
        <rect
          key={part}
          className={fill}
          style={NO_LINE}
          x={x}
          y={y}
          width={width}
          height={height}
        />
      )
    })}
    <path d="M1.5 1.5h12v12h-12zM5.5 1.5v12M9.5 1.5v12M1.5 5.5h12M1.5 9.5h12" />
    {lines}
  </>
)

// ---- Paste: the clipboard, what is pasted on the sheet over it ----
const PASTED = 'M6.5 6.5h8v8h-8z'
const pasted = (mark: ReactNode) =>
  row(
    <>
      <rect className="wd-f-tan" x="1.5" y="2.5" width="10" height="12" rx="1" />
      <rect className="wd-f-metal" x="4" y="1.5" width="5" height="2.5" rx=".5" />
    </>,
    <>
      {paper(PASTED)}
      {mark}
    </>,
    <path d={PASTED} />,
  )

// ---- Orientation: a letter over the arrow it is written along ----
const turned = (degrees: number) =>
  row(
    <g transform={`rotate(${degrees} 8 8)`}>
      <path d="M5.5 8 8 1.5 10.5 8M6.4 5.7h3.2" />
      {blue('M2.5 11h11M11.5 9l2 2-2 2')}
    </g>,
  )

// ---- Merge: the middle of a block of cells ----
const block = (middle: ReactNode) =>
  row(
    <>
      {paper('M1.5 2.5h13v11h-13z')}
      <path d="M1.5 5.5h13M1.5 10.5h13M8 2.5v3M8 10.5v3" />
      {middle}
    </>,
  )

// ---- Fill: the source edge and the way it runs, drawn downwards ----
const filled = (degrees: number) =>
  row(
    <g transform={`rotate(${degrees} 8 8)`}>
      {paper('M1.5 1.5h13v13h-13z')}
      <rect className="wd-f-blue-light" style={NO_LINE} x="2" y="2" width="12" height="2.5" />
      <path d="M1.5 4.5h13" />
      {blue('M8 6.5v6M5.5 10 8 12.5l2.5-2.5')}
    </g>,
  )

// ---- Row height and, transposed, column width ----
const heights = (arrows: string, text = false) => (
  <>
    {paper('M6.5 1.5h8v13h-8z')}
    <path d="M6.5 5.5h8M6.5 10.5h8" />
    {text && <path d="M8.5 8h4" />}
    {blue(arrows)}
  </>
)
const SET_HEIGHT = heights('M3 5.5v5M1.5 7 3 5.5 4.5 7M1.5 9 3 10.5 4.5 9')
const FIT_HEIGHT = heights('M3 1.5V5M1.5 3.5 3 5l1.5-1.5M3 14.5V11M1.5 12.5 3 11l1.5 1.5', true)

// ---- Outline: rows held by a bracket, or by the box that folds them ----
const bracketed = (
  <>
    {paper('M6.5 1.5h8v13h-8z')}
    <path d="M6.5 5.5h8M6.5 10.5h8" />
    {blue('M4.5 3.5h-2v9h2')}
  </>
)
const folding = (sign: string) => (
  <>
    {paper('M9.5 1.5h5v13h-5z')}
    <path d="M9.5 5.5h5M9.5 10.5h5M4 5.5v-2h3.5M4 10.5v2h3.5" />
    <rect className="wd-f-paper wd-s-blue" x="1.5" y="5.5" width="5" height="5" />
    {blue(sign)}
  </>
)

// ---- Breaks: the foot of one page over the head of the next ----
const PAGE_ENDS = paper('M3.5 1.5v4h9v-4M3.5 14.5v-4h9v4')
const DASHED = <path className="wd-s-blue" style={{ strokeDasharray: '2 1.5' }} d="M1.5 8h13" />

// ---- Print area: a dashed range on the page ----
const printRange = (
  <>
    {paper('M3.5 1.5h6l3 3v10h-9z')}
    <path d="M9.5 1.5v3h3" />
    <path className="wd-s-blue" style={{ strokeDasharray: '1.5 1' }} d="M5.5 6.5h5v5h-5z" />
  </>
)

// ---- Paper sizes: each sheet's own proportions at one height ----
const sized = (inchesWide: number, inchesTall: number) => {
  const width = Math.round((13 * inchesWide) / inchesTall)
  const x = Math.floor((16 - width) / 2) + 0.5
  return row(
    <>
      {paper(`M${x} 1.5h${width - 3}l3 3v10h-${width}z`)}
      <path d={`M${x + width - 3} 1.5v3h3`} />
    </>,
  )
}

// ---- Text to Columns: two cells and what parts them ----
const parted = (mark: string) =>
  row(
    <>
      {paper('M1.5 3.5h4v9h-4zM10.5 3.5h4v9h-4z')}
      <path className="wd-s-blue" style={{ strokeWidth: 1.3 }} d={mark} />
    </>,
  )

// ---- Notes: a sheet of note paper with its corner turned up ----
const NOTE = (
  <>
    {paper('M1.5 1.5h12v8l-4 4h-8z')}
    <path className="wd-f-shade" d="M9.5 13.5v-4h4z" />
  </>
)

// ---- Chart elements: a small chart with the element in blue ----
const bars = (x: number, base: number) => (
  <g className="wd-f-shade" style={NO_LINE}>
    <rect x={x} y={base - 3} width="2" height="3" />
    <rect x={x + 3} y={base - 5} width="2" height="5" />
    <rect x={x + 6} y={base - 4} width="2" height="4" />
  </g>
)
const chart = (x: number, base: number, element: ReactNode) => (
  <>
    {paper('M1.5 1.5h13v13h-13z')}
    {bars(x, base)}
    {element}
  </>
)
const keys = (...at: [number, number][]) => (
  <g className="wd-f-blue-mark" style={NO_LINE}>
    {at.map(([x, y]) => (
      <rect key={`${x}-${y}`} x={x} y={y} width="2" height="2" />
    ))}
  </g>
)
const LEGEND_RIGHT = chart(2.5, 11.5, keys([12, 5], [12, 8.5]))
const LABELS = chart(4, 13, blue('M4 8.5h2M7 6.5h2M10 7.5h2'))

export const SHEET_MENU_GLYPHS = {
  // ---- Paste ----
  pasteValues: pasted(blue('M8.3 9.5l1-.8V13M11 9.7a1 1 0 0 1 2 0c0 1-2 1.8-2 3.3h2.2')),
  pasteFormulas: pasted(
    blue(
      'M11 8.5c-.7-.4-1.3-.1-1.5.8l-.8 3.2c-.2.6-.6.8-1.1.6M8.4 10.2h2.4M11.2 10.2l2 2.8M13.4 10.2 10.8 13',
    ),
  ),
  pasteFormats: pasted(
    <>
      <path className="wd-f-tan" d="M8.5 8.5h4v2h-4z" />
      {blue('M10.5 10.5V13')}
    </>,
  ),
  pasteWidths: pasted(blue('M8 10.5h5M9.2 9.3 8 10.5l1.2 1.2M11.8 9.3 13 10.5l-1.2 1.2')),
  pasteNoBorders: pasted(
    <>
      <rect className="wd-f-blue-soft" style={NO_LINE} x="8.5" y="8.5" width="4" height="4" />
      <path style={{ strokeDasharray: '.5 1.5' }} d="M8.5 8.5h4v4h-4z" />
    </>,
  ),
  pasteDialog: pasted(
    <>
      <path d="M8.5 9h4" />
      <g className="wd-f-blue-mark" style={NO_LINE}>
        <circle cx="8.8" cy="12" r=".7" />
        <circle cx="10.5" cy="12" r=".7" />
        <circle cx="12.2" cy="12" r=".7" />
      </g>
    </>,
  ),

  underlineDouble: row(<path d="M4.5 1.5v5a3.5 3.5 0 0 0 7 0v-5M3.5 12.5h9M3.5 14.5h9" />),

  // ---- Orientation ----
  angleCcw: turned(-45),
  angleCw: turned(45),
  textUp: turned(-90),
  textDown: turned(90),
  textLevel: turned(0),

  // ---- Merge ----
  mergeCenter: block(
    blue('M3 8h2.5M4.3 6.8 5.5 8 4.3 9.2M13 8h-2.5M11.7 6.8 10.5 8l1.2 1.2M7.2 8h1.6'),
  ),
  mergeAcross: row(
    <>
      {paper('M1.5 2.5h13v11h-13z')}
      <path d="M1.5 6.5h13M1.5 9.5h13" />
      {blue('M4 4.5h8M4 8h8M4 11.5h8')}
    </>,
  ),
  mergeBlock: block(
    <rect className="wd-f-blue-light" style={NO_LINE} x="2" y="6" width="12" height="4" />,
  ),
  unmerge: block(
    <>
      <path d="M8 5.5v5" />
      {blue('M6.5 8h-3M4.7 6.8 3.5 8l1.2 1.2M9.5 8h3M11.3 6.8 12.5 8l-1.2 1.2')}
    </>,
  ),

  // ---- Insert, Delete, Format ----
  cellInsert: added(sheet(['cell'])),
  rowInsert: added(sheet(['row'])),
  columnInsert: added(sheet(['column'])),
  cellDelete: removed(sheet(['cell'])),
  rowDelete: removed(sheet(['row'])),
  columnDelete: removed(sheet(['column'])),
  rowHeight: row(SET_HEIGHT),
  rowAutofit: row(FIT_HEIGHT),
  columnWidth: row(transposed(SET_HEIGHT)),
  columnAutofit: row(transposed(FIT_HEIGHT)),
  cellFormat: row(sheet(['cell'], 'wd-f-blue-light', blue('M5.5 5.5h4v4h-4z'))),

  // ---- Fill ----
  fillDown: filled(0),
  fillLeft: filled(90),
  fillUp: filled(180),
  fillRight: filled(-90),
  fillSeries: row(
    <>
      {paper('M1.5 1.5h13v13h-13z')}
      <path className="wd-s-blue" style={{ strokeWidth: 2 }} d="M4.5 12v-1.5M8 12V8M11.5 12V4.5" />
    </>,
  ),
  fillFlash: row(<path className="wd-f-orange" d="M8.5 1.5h4l-2 4.5h3l-6 8.5 1.3-6h-3z" />),

  // ---- Clear ----
  clearContents: erased(
    <>
      {paper('M1.5 2.5h12v9h-12z')}
      <path d="M4 5.5h6M4 8h3" />
    </>,
  ),
  clearComments: erased(paper('M1.5 2.5h12v8h-7l-3 3v-3h-2z')),
  clearLinks: erased(
    <>
      <rect x="1.5" y="3.5" width="7" height="4" rx="2" />
      <rect x="6.5" y="5.5" width="7" height="4" rx="2" />
    </>,
  ),

  // ---- Sort & Filter, Find & Select ----
  sortCustom: row(
    <>
      <path d="M2 7 4 1.5 6 7M2.7 5.2h2.6M2 9.5h4l-4 5h4" />
      {blue('M9 3.5h5.5M9 8h4M9 12.5h2.5')}
    </>,
  ),
  replace: row(
    <>
      {paper('M1.5 1.5h6v5h-6z')}
      <path className="wd-f-blue-light" d="M8.5 9.5h6v5h-6z" />
      {blue('M10 3.5h2.5V7M11 5.7l1.5 1.5L14 5.7M6 12.5H3.5V9M2 10.3l1.5-1.5L5 10.3')}
    </>,
  ),
  goTo: row(
    <>
      {paper('M9.5 4.5h5v7h-5z')}
      {blue('M1.5 8H7M4.8 5.8 7 8l-2.2 2.2')}
    </>,
  ),

  // ---- Freeze Panes ----
  freezeHere: row(sheet(['top', 'left'], 'wd-f-blue-soft', blue('M1.5 5.5h12M5.5 1.5v12'))),
  freezeTop: row(sheet(['top'], 'wd-f-blue-soft', blue('M1.5 5.5h12'))),
  freezeLeft: row(sheet(['left'], 'wd-f-blue-soft', blue('M5.5 1.5v12'))),
  unfreeze: removed(sheet(['top', 'left'], 'wd-f-blue-soft')),

  // ---- Page Layout ----
  paperLetter: sized(8.5, 11),
  paperTabloid: sized(11, 17),
  paperLegal: sized(8.5, 14),
  paperExecutive: sized(7.25, 10.5),
  paperIso: sized(210, 297),
  printAreaSet: row(printRange),
  printAreaClear: removed(printRange),
  breakRemove: removed(
    <>
      {PAGE_ENDS}
      {DASHED}
    </>,
  ),
  breakReset: row(
    <>
      {PAGE_ENDS}
      {DASHED}
    </>,
    blue('M10 12.5a2.4 2.4 0 1 0 .9-1.9M10.5 8.8v2h2'),
    CORNER,
  ),
  rowTop: row(sheet(['top'])),
  rowPicked: row(sheet(['row'])),
  rowTopClear: removed(sheet(['top'])),
  columnLeft: row(sheet(['left'])),

  // ---- Data ----
  splitComma: parted('M8.5 10v1.2L7.4 13'),
  splitSemicolon: parted('M8.5 6v.2M8.5 10v1.2L7.4 13'),
  splitSpace: parted('M6.8 9.5v2h2.4v-2'),
  splitTab: parted('M6.7 8h2.6M8 6.7 9.3 8 8 9.3'),
  goalSeek: row(
    <>
      <circle className="wd-f-paper" cx="8" cy="8" r="6.5" />
      <circle cx="8" cy="8" r="3.5" />
      <circle className="wd-f-blue-mark" style={NO_LINE} cx="8" cy="8" r="1.4" />
    </>,
  ),
  dataTable: row(sheet(['top', 'left'], 'wd-f-shade', blue('M5.5 5.5h8v8h-8z'))),
  groupRows: row(bracketed),
  groupColumns: row(transposed(bracketed)),
  ungroupRows: removed(bracketed),
  ungroupColumns: removed(transposed(bracketed)),
  hideRows: row(folding('M3 8h2')),
  hideColumns: row(transposed(folding('M4 7v2'))),
  showRows: row(folding('M3 8h2M4 7v2')),
  showColumns: row(transposed(folding('M3 8h2M4 7v2'))),
  totalBelow: row(sheet(['bottom'])),
  totalRight: row(sheet(['right'])),
  outlineClear: erased(bracketed),

  // ---- Notes ----
  noteNew: added(NOTE),
  notePicture: row(
    <>
      {paper('M1.5 1.5h12v12h-12z')}
      <path className="wd-f-blue-light wd-s-blue" d="M3.5 11.5v-2l2.5-3 2.5 2.5 1.5-1.5 1.5 2v2z" />
      <circle className="wd-f-orange-mark" style={NO_LINE} cx="10" cy="4.5" r="1.2" />
    </>,
  ),
  noteShow: row(
    NOTE,
    <>
      <path className="wd-f-paper wd-s-blue" d="M6.5 12c1.8-2.8 6.2-2.8 8 0-1.8 2.8-6.2 2.8-8 0z" />
      <circle className="wd-f-blue-mark" style={NO_LINE} cx="10.5" cy="12" r="1" />
    </>,
    <ellipse cx="10.5" cy="12" rx="5.5" ry="3.7" />,
  ),
  notesAll: row(
    <>
      {paper('M4.5 4.5v-3h10v9h-3v-6z')}
      {paper('M1.5 4.5h10v6l-4 4h-6z')}
      <path className="wd-f-shade" d="M7.5 14.5v-4h4z" />
    </>,
  ),
  noteConvert: row(
    <>
      {paper('M1.5 1.5h8v5h-4l-2 2v-2h-2z')}
      {paper('M6.5 9.5h8v3l-2 2h-6z')}
      {blue('M12.5 2v5M11 5.5 12.5 7 14 5.5')}
    </>,
  ),
  notePane: row(
    <>
      {paper('M1.5 2.5h13v11h-13z')}
      <path d="M8.5 2.5v11" />
      <path className="wd-f-blue-light" d="M10.5 4.5h2v2h-2zM10.5 9h2v2h-2z" />
    </>,
  ),

  // ---- Chart Design ----
  elementTitle: row(chart(4, 13, blue('M5 4.5h6'))),
  elementAxisCategory: row(chart(4, 10, blue('M5 12.5h6'))),
  elementAxisValue: row(chart(5.5, 12.5, blue('M3.5 5.5v5'))),
  labelsValue: row(LABELS),
  labelsPercent: row(
    <>
      <circle className="wd-f-paper" cx="8" cy="8" r="6.5" />
      <path d="M8 8V1.5M8 8l5.6 3.2" />
      {blue('M10 5.5h2M4 9h2')}
    </>,
  ),
  labelsNamePercent: row(
    <>
      <circle className="wd-f-paper" cx="8" cy="9.5" r="5" />
      <path d="M8 9.5v-5M8 9.5l4.3 2.5" />
      {blue('M9.5 2h5M10.8 4h3.7M3.8 10h2')}
    </>,
  ),
  labelsNone: removed(LABELS),
  legendRight: row(LEGEND_RIGHT),
  legendTop: row(chart(4, 13, keys([5, 3.5], [9, 3.5]))),
  legendBottom: row(chart(4, 9.5, keys([5, 11.5], [9, 11.5]))),
  legendLeft: row(chart(5.5, 11.5, keys([2.5, 5], [2.5, 8.5]))),
  legendNone: removed(LEGEND_RIGHT),
  barsClustered: row(
    <>
      <path className="wd-f-blue wd-s-blue" d="M2.5 6.5h2v7h-2zM9.5 3.5h2v10h-2z" />
      <path className="wd-f-shade" d="M4.5 9.5h2v4h-2zM11.5 7.5h2v6h-2z" />
      <path d="M1.5 13.5h13" />
    </>,
  ),
  barsPercent: row(
    <>
      <path className="wd-f-shade" d="M3.5 2.5h4v4h-4zM9.5 2.5h4v7h-4z" />
      <path className="wd-f-blue wd-s-blue" d="M3.5 6.5h4v7h-4zM9.5 9.5h4v4h-4z" />
      <path d="M1.5 13.5h13" />
    </>,
  ),
} satisfies Record<string, Glyph>

export type SheetMenuGlyphName = keyof typeof SHEET_MENU_GLYPHS
export type MenuIconName = SheetMenuGlyphName | SheetIconName

const isOwn = (name: MenuIconName): name is SheetMenuGlyphName => name in SHEET_MENU_GLYPHS

/** the glyph of one menu row, 16px */
export function MenuIcon({ name }: { readonly name: MenuIconName }): ReactElement {
  return isOwn(name) ? <WordGlyph glyph={SHEET_MENU_GLYPHS[name]} /> : <SheetIcon name={name} />
}
