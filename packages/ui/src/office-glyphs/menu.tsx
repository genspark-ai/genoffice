import type { ReactNode } from 'react'
import type { Glyph } from '../word-glyph'

/**
 * Glyphs for the rows of the ribbon's dropdown menus, all on the 16 unit grid
 * they are shown at (see index.tsx for the grid and colour classes).
 */

const row = (body: ReactNode, over?: ReactNode, clear?: ReactNode): Glyph => ({
  box: 16,
  body: () => body,
  ...(over ? { badge: () => over } : {}),
  ...(clear ? { knock: () => clear } : {}),
})

/** our page, small: what goes on it is drawn over it */
const page = (on: ReactNode): Glyph =>
  row(
    <>
      <path className="wd-f-paper" d="M3.5 1.5h6l3 3v10h-9z" />
      <path d="M9.5 1.5v3h3" />
      {on}
    </>,
  )
const blue = (d: string) => <path className="wd-s-blue" d={d} />

// ---- Wrap Text: a picture and how the lines of text go around it ----
const picture = (x: number, y = 5.5) => (
  <rect className="wd-f-tan" x={x} y={y} width="6" height="5" />
)
const OUTER_LINES = 'M1.5 2.5h13M1.5 13.5h13'
const wrapLeft = (lines: string) =>
  row(
    <>
      {blue(`${OUTER_LINES}${lines}`)}
      {picture(1.5)}
    </>,
  )
// Tight and Through follow an outline, so theirs is no rectangle
const peakLeft = <path className="wd-f-tan" d="M1.5 11.5l3.5-7 3.5 7z" />

// ---- Align: two bars and the line they meet ----
const bars = (guide: string, a: [number, number, number, number], b: typeof a) =>
  row(
    <>
      {[a, b].map(([x, y, width, height], i) => (
        <rect key={i} className="wd-f-paper" x={x} y={y} width={width} height={height} />
      ))}
      {blue(guide)}
    </>,
  )

// ---- Page Number: a page with the number's place marked ----
const numberAt = (x: number, y: number) =>
  page(
    <rect
      className="wd-f-blue-mark"
      x={x}
      y={y}
      width="3"
      height="2.5"
      style={{ stroke: 'none' }}
    />,
  )

// ---- Breaks: the foot of one page over the head of the next ----
const pages = (between: ReactNode) =>
  row(
    <>
      <path className="wd-f-paper" d="M3.5 1.5v4h9v-4M3.5 14.5v-4h9v4" />
      {between}
    </>,
  )
const numeral = (d: string) =>
  row(
    <>
      <path className="wd-f-paper" d="M3.5 1.5v3h9v-3M3.5 14.5v-7h9v7" />
      {blue(d)}
    </>,
  )

const letterA = 'M5 12 8 4l3 8M6.1 9.2h3.8'

const removed = (glyph: ReactNode): Glyph =>
  row(
    glyph,
    <path className="wd-s-red" d="M10.5 10.5l4 4M14.5 10.5l-4 4" />,
    <rect x="9" y="9" width="7" height="7" />,
  )
const hfPage = (y: number, width: number) => (
  <>
    <path className="wd-f-paper" d="M3.5 1.5h6l3 3v10h-9z" />
    <path d="M9.5 1.5v3h3" />
    <rect
      className="wd-f-orange-band"
      x="5"
      y={y}
      width={width}
      height="2"
      style={{ stroke: 'none' }}
    />
  </>
)

// ---- Drop Cap: a paragraph, and the large letter among its lines or beside them ----
const paragraph = (lines: string, letterX?: number): Glyph => ({
  box: 32,
  body: () => (
    <>
      <path style={{ opacity: 0.6 }} d={lines} />
      {letterX !== undefined && (
        <path
          className="wd-s-blue"
          style={{ strokeWidth: 1.8 }}
          d={`M${letterX} 16.5l5.5-13 5.5 13m-9-4.5h7`}
        />
      )}
    </>
  ),
})

export const MENU_GLYPHS = {
  dropCapNone: paragraph(
    'M2.5 4.5h27M2.5 8.5h27M2.5 12.5h27M2.5 16.5h27M2.5 20.5h27M2.5 24.5h27M2.5 28.5h27',
  ),
  dropCapDropped: paragraph(
    'M17.5 4.5h12M17.5 8.5h12M17.5 12.5h12M17.5 16.5h12M2.5 20.5h27M2.5 24.5h27M2.5 28.5h27',
    2.5,
  ),
  dropCapMargin: paragraph(
    'M17.5 4.5h12M17.5 8.5h12M17.5 12.5h12M17.5 16.5h12M17.5 20.5h12M17.5 24.5h12M17.5 28.5h12',
    2.5,
  ),

  // ---- Wrap Text / Position ----
  wrapInline: row(
    <>
      {blue('M1.5 2.5h13M1.5 10.5h2M12.5 10.5h2M1.5 13.5h13')}
      {picture(5)}
    </>,
  ),
  wrapSquare: wrapLeft('M9.5 5.5h5M9.5 8h5M9.5 10.5h5'),
  wrapTight: row(
    <>
      {blue(`${OUTER_LINES}M7 5.5h7.5M8.3 8h6.2M10 10.5h4.5`)}
      {peakLeft}
    </>,
  ),
  wrapThrough: row(
    <>
      {blue(`${OUTER_LINES}M1.5 5.5h1.3M7 5.5h7.5M8.3 8h6.2M10 10.5h4.5`)}
      {peakLeft}
    </>,
  ),
  wrapTopBottom: row(
    <>
      {blue(OUTER_LINES)}
      {picture(5)}
    </>,
  ),
  wrapBehind: row(
    <>
      <rect className="wd-f-tan" x="4.5" y="3.5" width="7" height="9" />
      {blue('M1.5 2h13M1.5 6h13M1.5 10h13M1.5 14h13')}
    </>,
  ),
  wrapFront: row(
    blue('M1.5 2h13M1.5 6h13M1.5 10h13M1.5 14h13'),
    <rect className="wd-f-tan" x="4.5" y="3.5" width="7" height="9" />,
    <rect x="4.5" y="3.5" width="7" height="9" />,
  ),

  // ---- Bring Forward / Send Backward ----
  orderForward: row(
    <rect className="wd-f-paper" x="6.5" y="6.5" width="8" height="8" />,
    <rect className="wd-f-tan" x="1.5" y="1.5" width="8" height="8" />,
    <rect x="1.5" y="1.5" width="8" height="8" />,
  ),
  orderFront: row(
    <>
      <rect className="wd-f-paper" x="1.5" y="1.5" width="6" height="6" />
      <rect className="wd-f-paper" x="8.5" y="8.5" width="6" height="6" />
    </>,
    <rect className="wd-f-tan" x="4.5" y="4.5" width="7" height="7" />,
    <rect x="4.5" y="4.5" width="7" height="7" />,
  ),
  orderBackward: row(
    <rect className="wd-f-tan" x="1.5" y="1.5" width="8" height="8" />,
    <rect className="wd-f-paper" x="6.5" y="6.5" width="8" height="8" />,
    <rect x="6.5" y="6.5" width="8" height="8" />,
  ),
  orderBack: row(
    <rect className="wd-f-tan" x="4.5" y="4.5" width="7" height="7" />,
    <>
      <rect className="wd-f-paper" x="1.5" y="1.5" width="6" height="6" />
      <rect className="wd-f-paper" x="8.5" y="8.5" width="6" height="6" />
    </>,
    <>
      <rect x="1.5" y="1.5" width="6" height="6" />
      <rect x="8.5" y="8.5" width="6" height="6" />
    </>,
  ),

  // ---- Align ----
  objLeft: bars('M1.5 1.5v13', [3.5, 3.5, 6, 3], [3.5, 9.5, 11, 3]),
  objCenter: bars('M8 1v1.5M8 7v2M8 13v2', [5, 3, 6, 3.5], [2.5, 9.5, 11, 3]),
  objRight: bars('M14.5 1.5v13', [6.5, 3.5, 6, 3], [1.5, 9.5, 11, 3]),
  objTop: bars('M1.5 1.5h13', [3.5, 3.5, 3, 6], [9.5, 3.5, 3, 11]),
  objMiddle: bars('M1 8h1.5M7 8h2M13 8h2', [3, 5, 3.5, 6], [9.5, 2.5, 3, 11]),
  objBottom: bars('M1.5 14.5h13', [3.5, 6.5, 3, 6], [9.5, 1.5, 3, 11]),
  objDistributeH: row(
    <>
      <rect className="wd-f-paper" x="6.5" y="3.5" width="3" height="9" />
      {blue('M1.5 1.5v13M14.5 1.5v13M3 8h2M11 8h2')}
    </>,
  ),
  objDistributeV: row(
    <>
      <rect className="wd-f-paper" x="3.5" y="6.5" width="9" height="3" />
      {blue('M1.5 1.5h13M1.5 14.5h13M8 3v2M8 11v2')}
    </>,
  ),

  // ---- Group ----
  objGroup: row(
    <>
      <rect className="wd-f-paper" x="4.5" y="4.5" width="7" height="7" />
      {blue('M1.5 4V1.5H4M12 1.5h2.5V4M14.5 12v2.5H12M4 14.5H1.5V12')}
    </>,
  ),
  objUngroup: row(
    <>
      <rect className="wd-f-paper" x="1.5" y="1.5" width="5" height="5" />
      <rect className="wd-f-paper" x="9.5" y="9.5" width="5" height="5" />
      {blue('M9.5 6.5l3-3M10 3.5h2.5V6M6.5 9.5l-3 3M3.5 10v2.5H6')}
    </>,
  ),

  // ---- Rotate ----
  rotateRight: row(
    <>
      <path className="wd-f-paper" d="M2.5 14.5v-6h8v6z" />
      {blue('M4 6a5 5 0 0 1 9.5 1.5v2M11.5 7.8l2 2 2-2')}
    </>,
  ),
  rotateLeft: row(
    <>
      <path className="wd-f-paper" d="M5.5 14.5v-6h8v6z" />
      {blue('M12 6a5 5 0 0 0-9.5 1.5v2M.5 7.8l2 2 2-2')}
    </>,
  ),
  flipVertical: row(
    <>
      <path className="wd-f-paper" d="M2.5 6.5v-5l11 5z" />
      <path className="wd-f-shade" d="M2.5 9.5v5l11-5z" />
      {blue('M1 8h2M5 8h2M9 8h2M13 8h2')}
    </>,
  ),
  flipHorizontal: row(
    <>
      <path className="wd-f-paper" d="M6.5 13.5h-5l5-11z" />
      <path className="wd-f-shade" d="M9.5 13.5h5l-5-11z" />
      {blue('M8 1v2M8 5v2M8 9v2M8 13v2')}
    </>,
  ),

  // ---- Text Direction ----
  directionHorizontal: row(
    <>
      <path d={letterA} transform="translate(0 -2)" />
      {blue('M2 13.5h12M12 11.5l2 2-2 2')}
    </>,
  ),
  directionVertical: row(
    <>
      <path d={letterA} transform="translate(-2.5 0)" />
      {blue('M13.5 2v12M11.5 12l2 2 2-2')}
    </>,
  ),
  directionRotate90: row(
    <>
      <path d={letterA} transform="rotate(90 8 8) translate(0 2)" />
      {blue('M13.5 2v12M11.5 12l2 2 2-2')}
    </>,
  ),
  directionRotate270: row(
    <>
      <path d={letterA} transform="rotate(-90 8 8) translate(0 -2)" />
      {blue('M13.5 14V2M11.5 4l2-2 2 2')}
    </>,
  ),
  directionStacked: row(
    <>
      <path d="M3.5 7 6 1.5 8.5 7M4.4 5.2h3.2M3.5 14.5 6 9l2.5 5.5M4.4 12.7h3.2" />
      {blue('M13 2v12M11 12l2 2 2-2')}
    </>,
  ),

  // ---- Margins: where the guides cross the page ----
  marginNormal: page(blue('M5.5 2v12M10.5 5v9M4 5.5h8M4 12.5h8')),
  marginNarrow: page(blue('M4.8 2v12M11.2 5v9M4 3h5M4 13.2h8')),
  marginModerate: page(blue('M5 2v12M11 5v9M4 5.5h8M4 12.5h8')),
  marginWide: page(blue('M6.5 2v12M9.5 5v9M4 5.5h8M4 12.5h8')),
  marginMirrored: row(
    <>
      <path className="wd-f-paper" d="M.5 3.5h7v10h-7zM8.5 3.5h7v10h-7z" />
      {blue('M2 4v9M5.5 4v9M10.5 4v9M14 4v9')}
    </>,
  ),
  marginCustom: page(
    blue('M5.5 2v2M5.5 6v2M5.5 10v2M10.5 6v2M10.5 10v2M5 5.5h1M7.5 5.5h2M5 12.5h1M7.5 12.5h2'),
  ),

  // ---- Orientation ----
  pagePortrait: page(null),
  pageLandscape: row(
    <>
      <path className="wd-f-paper" d="M1.5 3.5h10l3 3v6h-13z" />
      <path d="M11.5 3.5v3h3" />
    </>,
  ),

  // ---- Columns ----
  columnsOne: page(blue('M5.5 6.5h5M5.5 8.5h5M5.5 10.5h5M5.5 12.5h5')),
  columnsTwo: page(
    blue('M5.2 6.5h2M5.2 8.5h2M5.2 10.5h2M5.2 12.5h2M8.8 6.5h2M8.8 8.5h2M8.8 10.5h2M8.8 12.5h2'),
  ),
  columnsThree: row(
    <>
      <path className="wd-f-paper" d="M1.5 1.5h10l3 3v10h-13z" />
      <path d="M11.5 1.5v3h3" />
      {blue(
        'M3.5 6.5h2M3.5 8.5h2M3.5 10.5h2M3.5 12.5h2M7 6.5h2M7 8.5h2M7 10.5h2M7 12.5h2M10.5 6.5h2M10.5 8.5h2M10.5 10.5h2M10.5 12.5h2',
      )}
    </>,
  ),

  columnsLeft: page(
    blue('M5.2 6.5h1M5.2 8.5h1M5.2 10.5h1M5.2 12.5h1M7.8 6.5h3M7.8 8.5h3M7.8 10.5h3M7.8 12.5h3'),
  ),
  columnsRight: page(
    blue('M5.2 6.5h3M5.2 8.5h3M5.2 10.5h3M5.2 12.5h3M9.8 6.5h1M9.8 8.5h1M9.8 10.5h1M9.8 12.5h1'),
  ),

  // ---- Breaks ----
  breakPage: pages(
    <path className="wd-s-blue" style={{ strokeDasharray: '2 1.5' }} d="M1.5 8h13" />,
  ),
  breakColumn: page(blue('M5.2 6.5h2M5.2 8.5h2M8.8 6.5h2M8.8 8.5h2M8.8 10.5h2M8.8 12.5h2')),
  breakTextWrapping: row(
    <>
      <path d="M1.5 2.5h13M1.5 13.5h13" />
      {blue('M13.5 5v4H4M6 7 4 9l2 2')}
    </>,
  ),
  breakNextPage: pages(blue('M8 6v4M6.5 8.5 8 10l1.5-1.5')),
  breakContinuous: page(blue('M5.5 5.5h3M5.5 10.5h5M5.5 12.5h5M4 8h8')),
  breakEvenPage: numeral('M6.3 9.6a1.7 1.7 0 0 1 3.4 0c0 1.3-3.4 2-3.4 3.6h3.4'),
  breakOddPage: numeral('M6.8 9.2 8.4 8.2v5'),

  // ---- Header, Footer, Page Number ----
  headerEdit: row(hfPage(4, 3.5)),
  headerRemove: removed(hfPage(4, 3.5)),
  footerEdit: row(hfPage(11, 6)),
  footerRemove: removed(hfPage(11, 3)),
  numberTopLeft: numberAt(4.5, 2.8),
  numberTopCenter: numberAt(6.5, 2.8),
  numberTopRight: numberAt(8.5, 5.5),
  numberBottomLeft: numberAt(4.5, 11),
  numberBottomCenter: numberAt(6.5, 11),
  numberBottomRight: numberAt(8.5, 11),
  numberFormat: page(blue('M7.5 6.5l-.8 6M9.5 6.5l-.8 6M5.7 8.3h5M5.4 10.7h5')),
  numberRemove: removed(
    <>
      <path className="wd-f-paper" d="M3.5 1.5h6l3 3v10h-9z" />
      <path d="M9.5 1.5v3h3" />
      {blue('M7 5.5l-.8 6M9 5.5l-.8 6M5.2 7.3h5M4.9 9.7h5')}
    </>,
  ),

  // ---- Text Box ----
  textBoxDraw: row(
    <>
      <rect className="wd-f-paper" x="1.5" y="2.5" width="13" height="11" />
      {blue('M5 11 8 4.5l3 6.5M6.1 8.8h3.8')}
    </>,
  ),
  textBoxVertical: row(
    <>
      <rect className="wd-f-paper" x="1.5" y="2.5" width="13" height="11" />
      <path className="wd-s-blue" transform="rotate(90 8 8)" d="M5 11 8 4.5l3 6.5M6.1 8.8h3.8" />
    </>,
  ),
  textBoxSimple: row(
    <>
      <rect className="wd-f-paper" x="1.5" y="2.5" width="13" height="11" />
      {blue('M4 5.5h8M4 8h8M4 10.5h5')}
    </>,
  ),

  // ---- Text Effects ----
  fxOutline: row(
    <path
      className="wd-f-paper wd-s-blue"
      d="M1.5 14 6.5 2h3l5 12h-3l-1.2-3H5.7l-1.2 3zM6.7 8.5h2.6L8 5z"
    />,
  ),
  fxShadow: row(
    <>
      <path style={{ opacity: 0.35, strokeWidth: 1.8 }} d="M5 14.5 9.5 3.5l4.5 11M6.7 10.8h5.6" />
      <path className="wd-s-blue" style={{ strokeWidth: 1.4 }} d="M2 13 6.5 2 11 13M3.7 9.3h5.6" />
    </>,
  ),
  fxReflection: row(
    <>
      <path className="wd-s-blue" style={{ strokeWidth: 1.3 }} d="M4 8 8 1l4 7M5.6 5.4h4.8" />
      <path style={{ opacity: 0.35, strokeWidth: 1.3 }} d="M4 10l4 5 4-5M5.6 12h4.8" />
    </>,
  ),
  fxGlow: row(
    <>
      <path
        className="wd-s-sky"
        style={{ opacity: 0.45, strokeWidth: 4 }}
        d="M4 13 8 3l4 10M5.5 9.5h5"
      />
      <path style={{ strokeWidth: 1.3 }} d="M4 13 8 3l4 10M5.5 9.5h5" />
    </>,
  ),

  // ---- Borders ▸ Horizontal Line: a rule between two lines of text ----
  horizontalLine: row(
    <>
      <path d="M1.5 5.5 3.3 1.5l1.8 4M2.1 4.2h2.4M1.5 14.5l1.8-4 1.8 4M2.1 13.2h2.4M7.5 2.5h7M7.5 5h7M7.5 11.5h7M7.5 14h7" />
      {blue('M1.5 8h13')}
    </>,
  ),

  // ---- Compare ----
  compareTwo: row(
    <>
      <path className="wd-f-paper" d="M.5 3.5h6v9h-6zM9.5 3.5h6v9h-6z" />
      <path d="M2.2 6h2.6M2.2 8h2.6M2.2 10h2.6" />
      {blue('M11.2 6h2.6M11.2 8h2.6M11.2 10h2.6')}
    </>,
  ),
  combineTwo: row(
    <>
      <path className="wd-f-paper" d="M.5 1.5h5v6h-5zM.5 9.5h5v5h-5zM10.5 4.5h5v7h-5z" />
      {blue('M7 8h2.5M8 6.5 9.5 8 8 9.5')}
    </>,
  ),

  // ---- Underline ▸ words only: two words, the gap between them left bare ----
  underlineWords: row(
    <>
      <path d="M1.8 10 4 4l2.2 6M2.6 8h2.8M9.8 10 12 4l2.2 6M10.6 8h2.8" />
      {blue('M1.5 13.5h5M9.5 13.5h5')}
    </>,
  ),

  // ---- Asian Layout: the character cells each one makes of the text ----
  asianHorizontal: row(
    <>
      <path className="wd-f-paper" d="M5.5 1.5h5v3h-5zM5.5 11.5h5v3h-5z" />
      {blue('M3 7.2 4.5 6v4M7 7a1.2 1.2 0 0 1 2.4 0c0 1-2.4 1.6-2.4 3h2.5M12 6v4')}
    </>,
  ),
  asianCombine: row(
    <>
      <path d="M1.5 1.5h13v13h-13z" />
      <path
        className="wd-f-blue-light wd-s-blue"
        d="M4 4h3v3H4zM9 4h3v3H9zM4 9h3v3H4zM9 9h3v3H9z"
      />
    </>,
  ),
  asianTwoLines: row(
    <>
      <path d="M4 2.5C1.8 5.5 1.8 10.5 4 13.5M12 2.5c2.2 3 2.2 8 0 11" />
      {blue('M5.5 6h5M5.5 10h5')}
    </>,
  ),
  asianFit: row(
    <>
      <path d="M1.5 1.5v13M14.5 1.5v13M5 9.5 8 2l3 7.5M6.1 6.8h3.8" />
      {blue('M3.5 12.5h9M5 11l-1.5 1.5L5 14M11 11l1.5 1.5L11 14')}
    </>,
  ),

  // ---- Insert: Table, Object, Size, Header & Footer ----
  textToTable: row(
    <>
      <path d="M1.5 2.5h6M1.5 5h6M1.5 7.5h4" />
      <path className="wd-f-paper" d="M6.5 9.5h8v5h-8zM10.5 9.5v5M6.5 12h8" />
      {blue('M10 3.5h2.5V7M11 5.7 12.5 7.2 14 5.7')}
    </>,
  ),
  textFromFile: page(blue('M5.5 6.5h5M5.5 8.5h5M5.5 10.5h5M5.5 12.5h3')),
  envelope: row(
    <>
      <rect className="wd-f-paper" x="1.5" y="3.5" width="13" height="9" />
      <path d="M1.5 3.5 8 8.5l6.5-5" />
    </>,
  ),
  numberTotal: row(
    <path className="wd-f-paper" d="M1.5 1.5h8v10h-8z" />,
    <>
      <path className="wd-f-paper" d="M5.5 4.5h5l3 3v7h-8z" />
      <path d="M10.5 4.5v3h3" />
    </>,
    <path d="M5.5 4.5h5l3 3v7h-8z" />,
  ),
} satisfies Record<string, Glyph>

export type MenuGlyphName = keyof typeof MENU_GLYPHS
