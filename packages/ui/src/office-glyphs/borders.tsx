import type { Glyph } from '../word-glyph'

/** the borders of a 2 x 2 block: every edge dotted, the chosen ones solid */
const edges = (solid: string, width?: number): Glyph => ({
  box: 32,
  body: () => (
    <>
      <path
        style={{ strokeDasharray: '.5 3', opacity: 0.55 }}
        d="M4.5 4.5h23v23h-23zM16 4.5v23M4.5 16h23"
      />
      {solid && <path style={{ strokeWidth: width }} d={solid} />}
    </>
  ),
})

/** The Borders menus of Docs' tables and Sheets' cells: one drawing per choice, one source for both */
export const BORDER_GLYPHS = {
  borderAll: edges('M4.5 4.5h23v23h-23zM16 4.5v23M4.5 16h23'),
  borderOuter: edges('M4.5 4.5h23v23h-23z'),
  borderThickOuter: edges('M4.5 4.5h23v23h-23z', 4),
  borderInner: edges('M16 4.5v23M4.5 16h23'),
  borderNone: edges(''),
  borderTop: edges('M4.5 4.5h23'),
  borderBottom: edges('M4.5 27.5h23'),
  borderLeft: edges('M4.5 4.5v23'),
  borderRight: edges('M27.5 4.5v23'),
  borderInsideH: edges('M4.5 16h23'),
  borderInsideV: edges('M16 4.5v23'),
  borderDiagonalDown: edges('M4.5 4.5l23 23'),
  borderDiagonalUp: edges('M4.5 27.5l23-23'),
} satisfies Record<string, Glyph>
