import type { CSSProperties } from 'react'
import type { Glyph } from '@genoffice/ui/word-glyph'

/**
 * Header & Footer, Shape Format and Zotero tab glyphs (see word-icons.tsx for
 * the grid and colour classes). Built from the parts the other tabs draw with:
 * the dog-eared page, the magnifier, the book.
 */

const NO_STROKE: CSSProperties = { stroke: 'none' }
const GREY: CSSProperties = { opacity: 0.55 }

const Page = () => (
  <>
    <path className="wd-f-paper" d="M6.5 2.5h13l6 6v21h-19z" />
    <path d="M19.5 2.5v6h6" />
  </>
)

const Clear = ({ d, w = 1 }: { d: string; w?: number }) => (
  <path style={{ fill: 'none', strokeWidth: w + 4 }} d={d} />
)

const DOWN = 'M16 7.5v10M12.5 14l3.5 3.5 3.5-3.5'
const UP = 'M16 24.5v-10M12.5 18l3.5-3.5 3.5 3.5'
const PLUS = 'M8 1.5v11M2.5 7h11'
const CROSS = 'M20.5 19.5l9 9M29.5 19.5l-9 9'
const REFRESH_16 =
  'M2.7 6.5a5.5 5.5 0 0 1 10.3-1M13.5 2v3.5H10M13.3 9.5a5.5 5.5 0 0 1-10.3 1M2.5 14v-3.5H6'

/** Paste's clipboard on the 16 grid, for the rows of its menu */
const Board16 = () => (
  <>
    <rect className="wd-f-tan" x="1.5" y="2.5" width="10" height="12" rx="1" />
    <rect className="wd-f-metal" x="4.5" y="1.5" width="4" height="2.5" rx="0.5" />
  </>
)
/** the sheet over the clipboard's lower right, which carries what the row keeps */
const sheet16 = <rect x="6.5" y="6.5" width="8" height="8" />
const Sheet16 = () => <rect className="wd-f-paper" x="6.5" y="6.5" width="8" height="8" />

export const CONTEXTUAL_GLYPHS = {
  // ---- Home ▸ Paste menu ----
  // Keep Source Formatting: a blue A, formatted as it came
  pasteSource: {
    box: 16,
    body: () => <Board16 />,
    knock: () => sheet16,
    badge: () => (
      <>
        <Sheet16 />
        <path className="wd-s-blue" d="M8.5 12.75l2-4.5 2 4.5M9.2 11.25h2.6" />
      </>
    ),
  },
  // Merge Formatting: two arrows meeting
  pasteMerge: {
    box: 16,
    body: () => <Board16 />,
    knock: () => sheet16,
    badge: () => (
      <>
        <Sheet16 />
        <path className="wd-s-blue" d="M8.25 8.5l2 2-2 2M12.75 8.5l-2 2 2 2" />
      </>
    ),
  },
  // Keep Text Only: a plain A
  pasteText: {
    box: 16,
    body: () => <Board16 />,
    knock: () => sheet16,
    badge: () => (
      <>
        <Sheet16 />
        <path d="M8.5 12.75l2-4.5 2 4.5M9.2 11.25h2.6" />
      </>
    ),
  },

  // ---- Header & Footer ----
  // Go to Header / Footer: the page with the strip it leads to, an arrow pointing at it
  hfGoToHeader: {
    box: 32,
    body: () => (
      <>
        <Page />
        <rect className="wd-f-orange-band" style={NO_STROKE} x="9.5" y="6.5" width="8" height="4" />
        <path className="wd-s-blue" d={UP} />
      </>
    ),
  },
  hfGoToFooter: {
    box: 32,
    body: () => (
      <>
        <Page />
        <rect
          className="wd-f-orange-band"
          style={NO_STROKE}
          x="9.5"
          y="22.5"
          width="13"
          height="4"
        />
        <path className="wd-s-blue" d={DOWN} />
      </>
    ),
  },
  // Close Header and Footer: a plain red cross
  hfClose: {
    box: 32,
    body: () => <path className="wd-s-red" style={{ strokeWidth: 1.8 }} d="M7 7l18 18M25 7L7 25" />,
  },

  // ---- Shape Format ----
  // Shape Outline: a square drawn by a pencil, over the bar of the outline colour
  shapeOutline: {
    box: 32,
    body: (accent) => (
      <>
        <rect className="wd-f-paper" x="4.5" y="4.5" width="18" height="18" />
        <rect
          x="3"
          y="26"
          width="26"
          height="4"
          style={{ fill: accent ?? 'var(--wd-ico-bar)', stroke: 'none' }}
        />
      </>
    ),
    knock: () => <path style={{ strokeWidth: 3 }} d="M13.5 21.5l1.5-5L26 5.5l3.5 3.5L18.5 20z" />,
    badge: () => (
      <>
        <path className="wd-f-blue-soft wd-s-blue" d="M15 16.5L26 5.5 29.5 9l-11 11z" />
        <path className="wd-s-blue" d="M15 16.5l3.5 3.5-5 1.5zM23.5 8L27 11.5" />
      </>
    ),
  },

  // ---- Zotero ----
  // Quick Cite: the magnifier with a quotation mark in its lens
  zoteroQuickCite: {
    box: 32,
    body: () => (
      <>
        <circle className="wd-f-paper" cx="12.5" cy="12.5" r="9" />
        <path d="M19 19l9 9" />
        <path
          className="wd-s-red"
          d="M11.5 9.5c-2 .5-2.8 2-2.8 4.5h2.8v-2.5H9M17 9.5c-2 .5-2.8 2-2.8 4.5H17v-2.5h-2.5"
        />
      </>
    ),
  },
  // Library: a shelf of three books, the last one leaning
  zoteroLibrary: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-tan" x="3.5" y="5.5" width="6" height="22" />
        <rect className="wd-f-paper" x="9.5" y="8.5" width="6" height="19" />
        <path className="wd-f-blue-light" d="M18 7.6l5.7-1.6 5 19.3-5.7 1.6z" />
        <path d="M3.5 10.5h6M9.5 13.5h6M2.5 27.5h15" />
      </>
    ),
  },
  // Add/Edit Citation: quotation marks on the page, a green + over its corner
  zoteroCitation: {
    box: 32,
    body: () => (
      <>
        <Page />
        <path
          className="wd-s-red"
          d="M14.5 13.5c-3 .8-4 3-4 6.5h4v-4h-3.7M21.5 13.5c-3 .8-4 3-4 6.5h4v-4h-3.7"
        />
        <path style={GREY} d="M10.5 25.5h11" />
      </>
    ),
    knock: () => <Clear w={1.8} d={PLUS} />,
    badge: () => <path className="wd-s-green" style={{ strokeWidth: 1.8 }} d={PLUS} />,
  },
  // Add/Edit Bibliography: the page of hanging-indent entries
  zoteroBibliography: {
    box: 32,
    body: () => (
      <>
        <Page />
        <path className="wd-s-blue" d="M10.5 12.5h11M10.5 18.5h11M10.5 24.5h11" />
        <path style={GREY} d="M13.5 15.5h8M13.5 21.5h8" />
      </>
    ),
  },
  // Document Preferences: the page, a pair of sliders over its lower right
  zoteroPreferences: {
    box: 32,
    body: () => (
      <>
        <Page />
        <path style={GREY} d="M10.5 11.5h11M10.5 14.5h3" />
      </>
    ),
    knock: () => <rect x="13.5" y="16" width="18.5" height="15" />,
    badge: () => (
      <>
        <path d="M15.5 20.5h15M15.5 26.5h15" />
        <circle className="wd-f-paper wd-s-blue" cx="20" cy="20.5" r="2" />
        <circle className="wd-f-paper wd-s-blue" cx="26" cy="26.5" r="2" />
      </>
    ),
  },
  // Refresh: two blue arrows chasing each other round
  zoteroRefresh: {
    box: 32,
    body: () => (
      <path
        className="wd-s-blue"
        d="M5.4 13a11 11 0 0 1 20.6-2M27 4.5V11h-6.5M26.6 19A11 11 0 0 1 6 21M5 27.5V21h6.5"
      />
    ),
  },
  zoteroAutoRefresh: {
    box: 16,
    body: () => <path className="wd-s-blue" d={REFRESH_16} />,
  },
  // Unlink Citations: Insert's link, a red cross over its lower right
  zoteroUnlink: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="7.5" width="17" height="9" rx="4.5" />
        <rect x="12.5" y="11.5" width="17" height="9" rx="4.5" />
      </>
    ),
    knock: () => <Clear w={1.8} d={CROSS} />,
    badge: () => <path className="wd-s-red" style={{ strokeWidth: 1.8 }} d={CROSS} />,
  },
} satisfies Record<string, Glyph>
