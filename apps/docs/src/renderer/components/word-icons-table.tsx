import type { CSSProperties, ReactNode } from 'react'
import { BORDER_GLYPHS } from '@genoffice/ui/office-glyphs'
import type { Glyph } from '@genoffice/ui/word-glyph'

/**
 * Table Design and Table Layout glyphs (see word-icons.tsx for the grid and
 * colour classes). One table is shared by all of them: a 3 x 3 grid in a whole
 * frame. What a command acts on is tinted blue; what it adds is green, what it
 * takes away red.
 */

const NO_STROKE: CSSProperties = { stroke: 'none' }
const DOTTED: CSSProperties = { strokeDasharray: '1 2' }
/** text lines and quiet rules, a step lighter than outlines */
const GREY: CSSProperties = { opacity: 0.55 }
const MARK: CSSProperties = { strokeWidth: 1.8 }

/** the shared table, 3 columns of 8 and 3 rows of 7 */
const FRAME = 'M4.5 5.5h24v21h-24z'
const RULES = 'M4.5 12.5h24M4.5 19.5h24M12.5 5.5v21M20.5 5.5v21'

function Table({ tint, children }: { tint?: string; children?: ReactNode }) {
  return (
    <>
      <path className="wd-f-paper" style={NO_STROKE} d={FRAME} />
      {tint && <path className="wd-f-blue-soft" style={NO_STROKE} d={tint} />}
      {children}
      <path d={FRAME + RULES} />
    </>
  )
}

/** clearance round a stroked badge: the same path, 2 units wider each side */
const Clear = ({ d, w = 1.8 }: { d: string; w?: number }) => (
  <path style={{ fill: 'none', strokeWidth: w + 4 }} d={d} />
)

const CROSS = 'M20.5 19.5l9 9M29.5 19.5l-9 9'
const PLUS = 'M25 19v11M19.5 24.5h11'

/** a paintbrush lying down-left, for Border Painter */
const BRUSH_HANDLE = 'M19 20l8.4-8.4a1.5 1.5 0 0 1 2.1 2.1L21.1 22.1z'
const BRUSH_HEAD = 'M19 20l2.1 2.1c0 3-3 5.4-7.6 5.4 0-4 2.1-7.5 5.5-7.5z'

/** the pencil of Pen Color, tip down-left over the colour bar */
const PEN_BODY = 'M9.5 16.5L22 4l4 4-12.5 12.5z'
const PEN_TIP = 'M9.5 16.5l4 4-5.5 1.5z'

/** Alignment grid: a cell with two lines of text parked in one of nine places */
export const cellAlignGlyph = (
  v: 'top' | 'center' | 'bottom',
  h: 'left' | 'center' | 'right',
): Glyph => {
  const y = { top: 4.5, center: 6.5, bottom: 8.5 }[v]
  const at = (w: number) => ({ left: 3.5, center: 8 - w / 2, right: 12.5 - w })[h]
  return {
    box: 16,
    body: () => (
      <>
        <rect className="wd-f-paper" x="1.5" y="1.5" width="13" height="13" />
        <path className="wd-s-blue" d={`M${at(7)} ${y}h7M${at(4)} ${y + 3}h4`} />
      </>
    ),
  }
}

export const TABLE_GLYPHS = {
  // ---- Table Design ----
  // Border Styles: three rules of growing weight, the last one blue
  tableBorderStyles: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper" x="3.5" y="4.5" width="25" height="23" />
        <path d="M7.5 9.5h17" />
        <path style={{ strokeDasharray: '3 2' }} d="M7.5 14.5h17" />
        <path style={{ strokeWidth: 2 }} d="M7.5 18.5h17" />
        <path className="wd-s-blue" style={{ strokeWidth: 3 }} d="M7.5 23h17" />
      </>
    ),
  },
  // Pen Color: a pencil over the bar of the colour it draws in
  tablePenColor: {
    box: 32,
    body: (accent) => (
      <>
        <path className="wd-f-paper" d={PEN_BODY} />
        <path d="M19 7l4 4" />
        <path className="wd-f-tan" d={PEN_TIP} />
        <rect
          x="3"
          y="26"
          width="26"
          height="4"
          style={{ fill: accent ?? 'var(--wd-ico-bar)', stroke: 'none' }}
        />
      </>
    ),
  },
  // Border Painter: the table, a brush laid across its lower right corner
  tableBorderPainter: {
    box: 32,
    body: () => <Table />,
    knock: () => (
      <g style={{ strokeWidth: 3 }}>
        <path d={BRUSH_HANDLE} />
        <path d={BRUSH_HEAD} />
      </g>
    ),
    badge: () => (
      <>
        <path className="wd-f-paper" d={BRUSH_HANDLE} />
        <path className="wd-f-blue-light wd-s-blue" d={BRUSH_HEAD} />
      </>
    ),
  },

  // ---- Table Design ▸ Borders: the button shows the last choice, the menu all of them ----
  ...BORDER_GLYPHS,

  // ---- Table Layout ▸ Table ----
  // Select: the table with one cell tinted, a pointer over its lower right
  tableSelect: {
    box: 32,
    body: () => <Table tint="M12.5 12.5h8v7h-8z" />,
    knock: () => (
      <path style={{ strokeWidth: 3 }} d="M18.5 14.5l10 10H24l2.3 4.6-2 1-2.4-4.7-3.4 3.1z" />
    ),
    badge: () => (
      <path className="wd-f-paper" d="M18.5 14.5l10 10H24l2.3 4.6-2 1-2.4-4.7-3.4 3.1z" />
    ),
  },
  // Select ▾: what each choice takes, tinted
  tableSelectCell: { box: 32, body: () => <Table tint="M12.5 12.5h8v7h-8z" /> },
  tableSelectColumn: { box: 32, body: () => <Table tint="M12.5 5.5h8v21h-8z" /> },
  tableSelectRow: { box: 32, body: () => <Table tint="M4.5 12.5h24v7h-24z" /> },
  tableSelectTable: { box: 32, body: () => <Table tint={FRAME} /> },
  // View Gridlines: the table with nothing but dotted rules
  tableGridlines: {
    box: 32,
    body: () => (
      <>
        <path className="wd-f-paper" style={NO_STROKE} d={FRAME} />
        <path className="wd-s-blue" style={DOTTED} d={FRAME + RULES} />
      </>
    ),
  },
  // Properties: the table, a list of settings over its lower right
  tableProperties: {
    box: 32,
    body: () => <Table />,
    knock: () => <rect x="13.5" y="12.5" width="18.5" height="19" />,
    badge: () => (
      <>
        <rect className="wd-f-paper" x="15.5" y="14.5" width="14" height="15" />
        <path className="wd-s-blue" d="M18.5 18.5h1M18.5 22h1M18.5 25.5h1" />
        <path d="M21.5 18.5h5M21.5 22h5M21.5 25.5h5" />
      </>
    ),
  },

  // ---- Table Layout ▸ Rows & Columns ----
  tableDelete: {
    box: 32,
    body: () => <Table />,
    knock: () => <Clear d={CROSS} />,
    badge: () => <path className="wd-s-red" style={MARK} d={CROSS} />,
  },
  tableDeleteCells: {
    box: 32,
    body: () => <Table tint="M4.5 12.5h8v7h-8z" />,
    knock: () => <Clear d={CROSS} />,
    badge: () => <path className="wd-s-red" style={MARK} d={CROSS} />,
  },
  tableDeleteColumn: {
    box: 32,
    body: () => <Table tint="M12.5 5.5h8v21h-8z" />,
    knock: () => <Clear d={CROSS} />,
    badge: () => <path className="wd-s-red" style={MARK} d={CROSS} />,
  },
  tableDeleteRow: {
    box: 32,
    body: () => <Table tint="M4.5 12.5h24v7h-24z" />,
    knock: () => <Clear d={CROSS} />,
    badge: () => <path className="wd-s-red" style={MARK} d={CROSS} />,
  },
  // Insert Above / Below / Left / Right: the new row or column in blue, set
  // apart from the table, a whole arrow in the gap saying which way it goes in
  tableInsertAbove: {
    box: 32,
    body: () => (
      <>
        <path className="wd-f-blue-soft wd-s-blue" d="M4.5 2.5h24v6h-24zM12.5 2.5v6M20.5 2.5v6" />
        <path className="wd-f-paper" d="M4.5 18.5h24v11h-24z" />
        <path d="M4.5 24h24M12.5 18.5v11M20.5 18.5v11" />
        <path className="wd-s-blue" d="M16.5 16v-5M14 13.5l2.5-2.5 2.5 2.5" />
      </>
    ),
  },
  tableInsertBelow: {
    box: 32,
    body: () => (
      <>
        <path
          className="wd-f-blue-soft wd-s-blue"
          d="M4.5 23.5h24v6h-24zM12.5 23.5v6M20.5 23.5v6"
        />
        <path className="wd-f-paper" d="M4.5 2.5h24v11h-24z" />
        <path d="M4.5 8h24M12.5 2.5v11M20.5 2.5v11" />
        <path className="wd-s-blue" d="M16.5 16v5M14 18.5l2.5 2.5 2.5-2.5" />
      </>
    ),
  },
  tableInsertLeft: {
    box: 32,
    body: () => (
      <>
        <path className="wd-f-blue-soft wd-s-blue" d="M2.5 4.5h6v24h-6zM2.5 12.5h6M2.5 20.5h6" />
        <path className="wd-f-paper" d="M18.5 4.5h11v24h-11z" />
        <path d="M24 4.5v24M18.5 12.5h11M18.5 20.5h11" />
        <path className="wd-s-blue" d="M16 16.5h-5M13.5 14L11 16.5l2.5 2.5" />
      </>
    ),
  },
  tableInsertRight: {
    box: 32,
    body: () => (
      <>
        <path className="wd-f-blue-soft wd-s-blue" d="M23.5 4.5h6v24h-6zM23.5 12.5h6M23.5 20.5h6" />
        <path className="wd-f-paper" d="M2.5 4.5h11v24h-11z" />
        <path d="M8 4.5v24M2.5 12.5h11M2.5 20.5h11" />
        <path className="wd-s-blue" d="M16 16.5h5M18.5 14l2.5 2.5-2.5 2.5" />
      </>
    ),
  },
  tableInsertCells: {
    box: 32,
    body: () => <Table tint="M12.5 12.5h8v7h-8z" />,
    knock: () => <Clear d={PLUS} />,
    badge: () => <path className="wd-s-green" style={MARK} d={PLUS} />,
  },

  // ---- Table Layout ▸ Merge ----
  // Merge Cells: the middle row is one cell, two arrows meeting in it
  tableMerge: {
    box: 32,
    body: () => (
      <>
        <path className="wd-f-paper" style={NO_STROKE} d={FRAME} />
        <path className="wd-f-blue-soft" style={NO_STROKE} d="M4.5 11.5h24v9h-24z" />
        <path d="M4.5 5.5h24v21h-24zM4.5 11.5h24M4.5 20.5h24M16.5 5.5v6M16.5 20.5v6" />
        <path
          className="wd-s-blue"
          d="M7 16h7M11.5 13.5L14 16l-2.5 2.5M26 16h-7M21.5 13.5L19 16l2.5 2.5"
        />
      </>
    ),
  },
  // Split Cells: the middle row's cell comes apart along a blue rule
  tableSplitCells: {
    box: 32,
    body: () => (
      <>
        <path className="wd-f-paper" style={NO_STROKE} d={FRAME} />
        <path className="wd-f-blue-soft" style={NO_STROKE} d="M4.5 11.5h24v9h-24z" />
        <path d="M4.5 5.5h24v21h-24zM4.5 11.5h24M4.5 20.5h24M16.5 5.5v6M16.5 20.5v6" />
        <path
          className="wd-s-blue"
          d="M16.5 11.5v9M14 16H7M9.5 13.5L7 16l2.5 2.5M19 16h7M23.5 13.5L26 16l-2.5 2.5"
        />
      </>
    ),
  },
  // Split Table: two tables, a blue dashed cut between them
  tableSplit: {
    box: 32,
    body: () => (
      <>
        <path className="wd-f-paper" d="M4.5 2.5h24v10h-24zM4.5 19.5h24v10h-24z" />
        <path d="M4.5 7.5h24M12.5 2.5v10M20.5 2.5v10M4.5 24.5h24M12.5 19.5v10M20.5 19.5v10" />
        <path className="wd-s-blue" style={{ strokeDasharray: '2 1.5' }} d="M2.5 16h28" />
      </>
    ),
  },

  // ---- Table Layout ▸ Cell Size ----
  // AutoFit: the table under a blue arrow stretched to its width
  tableAutoFit: {
    box: 32,
    body: () => (
      <>
        <path className="wd-s-blue" d="M4.5 5.5h24M7.5 2.5l-3 3 3 3M25.5 2.5l3 3-3 3" />
        <path className="wd-f-paper" d="M4.5 11.5h24v17h-24z" />
        <path d="M4.5 17h24M4.5 22.5h24M12.5 11.5v17M20.5 11.5v17" />
      </>
    ),
  },
  tableDistributeRows: {
    box: 16,
    body: () => (
      <>
        <rect className="wd-f-paper" x="1.5" y="1.5" width="8" height="13" />
        <path d="M1.5 5.5h8M1.5 10.5h8" />
        <path className="wd-s-blue" d="M13 2v12M11.5 3.5L13 2l1.5 1.5M11.5 12.5L13 14l1.5-1.5" />
      </>
    ),
  },
  tableDistributeColumns: {
    box: 16,
    body: () => (
      <>
        <rect className="wd-f-paper" x="1.5" y="1.5" width="13" height="8" />
        <path d="M5.5 1.5v8M10.5 1.5v8" />
        <path className="wd-s-blue" d="M2 13h12M3.5 11.5L2 13l1.5 1.5M12.5 11.5L14 13l-1.5 1.5" />
      </>
    ),
  },

  // ---- Table Layout ▸ Alignment ----
  // Cell Margins: one cell, blue guides inside its edges, text between them
  tableCellMargins: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper" x="4.5" y="4.5" width="23" height="23" />
        <path className="wd-s-blue" d="M9.5 5v22M22.5 5v22M5 9.5h22M5 22.5h22" />
        <path style={GREY} d="M12 13.5h8M12 16h8M12 18.5h5" />
        <rect x="4.5" y="4.5" width="23" height="23" />
      </>
    ),
  },

  // ---- Table Layout ▸ Data ----
  // Sort on a big button: A over Z, an arrow running down beside them
  tableSort: {
    box: 32,
    body: () => (
      <>
        <path className="wd-s-blue" d="M4.5 13.5l4-11 4 11M5.9 9.5h5.2" />
        <path d="M5 18.5h7l-7 10h7M22.5 3.5v25M17.5 23.5l5 5 5-5" />
      </>
    ),
  },
  // Repeat Header Rows: the head of the table in blue, handed on by an arrow
  tableRepeatHeader: {
    box: 32,
    body: () => (
      <>
        <path className="wd-f-paper" d="M4.5 3.5h18v25h-18z" />
        <path
          className="wd-f-blue-light"
          style={NO_STROKE}
          d="M4.5 3.5h18v5h-18zM4.5 18.5h18v5h-18z"
        />
        <path d="M4.5 3.5h18v25h-18zM4.5 8.5h18M4.5 13.5h18M4.5 18.5h18M4.5 23.5h18" />
        <path className="wd-s-blue" d="M25 6h4.5v15H25M27.5 18.5L25 21l2.5 2.5" />
      </>
    ),
  },
  // Convert to Text: a table at the upper left, lines of text at the lower right
  tableToText: {
    box: 32,
    body: () => (
      <>
        <path className="wd-f-paper" d="M2.5 2.5h17v14h-17z" />
        <path d="M2.5 7.5h17M2.5 12h17M8.5 2.5v14M14 2.5v14" />
        <path d="M14.5 21.5h15M14.5 25.5h15M14.5 29.5h9" />
        <path className="wd-s-blue" d="M5.5 20v6h5.5M8.5 23.5L11 26l-2.5 2.5" />
      </>
    ),
  },
  // Formula: a plain "fx", the f in ink and the x in blue
  tableFormula: {
    box: 32,
    body: () => (
      <>
        <path d="M16.5 5c-3.5-1.5-5.5 0-6 3.5L8 23.5c-.6 3.5-2.4 5-5 4M6.5 13.5h8.5" />
        <path className="wd-s-blue" d="M17.5 15.5l9 11M27.5 15.5l-11 11" />
      </>
    ),
  },
} satisfies Record<string, Glyph>
