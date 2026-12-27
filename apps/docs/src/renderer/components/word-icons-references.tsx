import type { CSSProperties } from 'react'
import type { Glyph } from '@genoffice/ui/word-glyph'

/** mid-grey body-text lines: the outline colour, knocked back, square-ended */
const GREY: CSSProperties = { opacity: 0.55, strokeLinecap: 'butt' }

/** badge stroke for the + and ! marks on this tab */
const BADGE: CSSProperties = { strokeWidth: 1.5, strokeLinecap: 'butt' }

/** the suite's dog-eared page (same shape as the Insert tab), 32 grid */
const Page32 = () => (
  <>
    <path d="M6.5 2.5h13l6 6v21h-19z" />
    <path d="M19.5 2.5v6h6" />
  </>
)

/** the same page at half scale on the 16 grid */
const Page16 = () => (
  <>
    <path d="M3.5 1.5h7l3 3v11h-10z" />
    <path d="M10.5 1.5v3h3" />
  </>
)

/**
 * the green + over a full-size shape's top-left corner (32 grid), placed and
 * sized like New Comment's; the knock is the + grown by 2 units, so the
 * outline under it stops short with a clean gap
 */
const plus32Badge = () => (
  <path className="wd-s-green" style={{ strokeWidth: 1.8 }} d="M8 1.5v11M2.5 7h11" />
)
const plus32Knock = () => <path d="M5 0h6v4h5.5v6H11v5.5H5V10H0V4h5z" />

/**
 * Citation scroll (Insert Citation / Mark Citation), placed like Word's: the
 * sheet rolled onto a rod at the top that runs out to the right, and onto a
 * thicker roll at the foot that runs out to the left; the cited line a red
 * rule. Built from straight rods, not a curl. The green + is its badge.
 */
const Scroll32 = () => (
  <>
    <path d="M8.5 6.5v18M24.5 6.5v18" />
    <rect x="8.5" y="2.5" width="21" height="4" rx="2" />
    <rect x="3.5" y="24.5" width="21" height="5" rx="2.5" />
    <path className="wd-s-red" style={{ strokeLinecap: 'butt' }} d="M13.5 15.5h8" />
  </>
)

/** an open book on the 16 grid, both pages closed off at the foot (spine at x=8) */
const OpenBook16 = ({ foot }: { foot: number }) => (
  <>
    <path
      d={`M1.5 2.5h4.5c.8 0 1.5.4 2 1 .5-.6 1.2-1 2-1h4.5V${foot}H10c-.8 0-1.5.4-2 1-.5-.6-1.2-1-2-1H1.5z`}
    />
    <path d={`M8 3.5v${foot - 2.5}`} />
  </>
)

/** glyphs for the References tab (see word-icons.tsx for the grid and colour classes) */
export const REFERENCES_GLYPHS = {
  // ---- Table of Contents ----
  // a page with a short title line, then four entries each run out to a page number
  refToc: {
    box: 32,
    body: () => (
      <>
        <Page32 />
        <path
          style={GREY}
          d="M10.5 10.5h5M10.5 14.5h7M19.5 14.5h2M10.5 18.5h7M19.5 18.5h2M10.5 22.5h7M19.5 22.5h2M10.5 26.5h7M19.5 26.5h2"
        />
      </>
    ),
  },
  // Add Text: a page with a grey and a blue line, the green + over its top-left corner
  refAddText: {
    box: 16,
    body: () => (
      <>
        <Page16 />
        <path style={GREY} d="M6.5 8.5h5" />
        <path className="wd-s-blue" style={{ strokeLinecap: 'butt' }} d="M6.5 11.5h5" />
      </>
    ),
    // the + grown by 1 unit
    knock: () => <path d="M2.25 0h3.5v2.25H8.5v3.5H5.75V8.5h-3.5V5.75H0v-3.5h2.25z" />,
    badge: () => <path className="wd-s-green" style={BADGE} d="M4 .5v7M.5 4h7" />,
  },
  // Update Table: a blank page and a tall red "!" beside it
  refUpdateTable: {
    box: 16,
    body: () => (
      <>
        <g transform="translate(-2 0)">
          <Page16 />
        </g>
        <path className="wd-s-red" style={BADGE} d="M14 1.5v9M14 12.5v2" />
      </>
    ),
  },

  // ---- Footnotes ----
  // Insert Footnote: no page — large thin "ab" with a small red superscript 1
  refFootnote: {
    box: 32,
    body: () => (
      <>
        <path d="M3.5 15c1.2-1.3 2.7-2 4.5-2 3 0 4.5 1.7 4.5 4.8v9.7" />
        <path d="M12.5 19.8c-1.3-.3-2.8-.4-4.3-.4-3.2 0-5.7 1.3-5.7 4.2s2 4.2 4.6 4.2c2.6 0 4.4-1.4 5.4-3.6" />
        <path d="M15.5 7.5v20" />
        <path d="M15.5 18c.9-3 3-5 5.8-5 3.6 0 5.7 3.2 5.7 7.3s-2.1 7.4-5.7 7.4c-2.8 0-4.9-2-5.8-5" />
        <path className="wd-s-red" d="m26.5 4.5 2-2v8" />
      </>
    ),
  },
  // Insert Endnote: two full-size frames stacked back to front; a blue
  // bracketed "i" over the front one's lower right, its outline stopping short
  refEndnote: {
    box: 32,
    body: () => (
      <>
        {/* the back frame drawn only where it shows past the front one */}
        <path d="M5.5 24.5h-4v-22h22v4" />
        <rect x="5.5" y="6.5" width="21" height="21" />
      </>
    ),
    // the brackets' box grown by 2 units
    knock: () => <rect x="12.5" y="15" width="19.5" height="17" rx="1" />,
    badge: () => (
      <g className="wd-s-blue" style={{ strokeLinecap: 'butt' }}>
        <path d="M18.5 17.5h-3.5v13h3.5M26.5 17.5h3.5v13h-3.5M22.5 23.5v5" />
        <path style={{ strokeWidth: 1.5, strokeLinecap: 'round' }} d="M22.5 20.5v.1" />
      </g>
    ),
  },
  // Next Footnote: small "ab¹", a blue arrow running on out of the b
  refNextFootnote: {
    box: 16,
    body: () => (
      <g style={{ strokeWidth: 1 }}>
        <path d="M1.2 6.5c.5-.7 1.2-1 2-1 1.3 0 2 .7 2 2v5" />
        <path d="M5.2 9c-.6-.2-1.3-.3-2-.3-1.3 0-2.4.7-2.4 1.9s.9 1.9 2.1 1.9c1 0 1.8-.6 2.3-1.4" />
        <path d="M6.5 2.5v10M6.5 8c.4-1.5 1.3-2.5 2.5-2.5 1.5 0 2.4 1.4 2.5 3.3" />
        <path className="wd-s-red" d="m12.3 2.2 1-1v3.3" />
      </g>
    ),
    // the arrow grown by 1 unit: the b's stem foot stops short of it
    knock: () => <path d="M7.5 11.5H11V9.1l1.1-.1 3.9 3.5-3.9 3.5-1.1-.1v-2.4H7.5z" />,
    badge: () => (
      <path className="wd-s-blue" style={{ strokeWidth: 1 }} d="M8.5 12.5h6M12 10l2.5 2.5L12 15" />
    ),
  },
  // Show Notes: a window split across, the notes pane below picked out in blue
  refShowNotes: {
    box: 16,
    body: () => (
      <>
        {/* the window's top half in black, the notes pane outlined in blue */}
        <path d="M1.5 7.5v-6h13v6" />
        <rect className="wd-s-blue" x="1.5" y="7.5" width="13" height="7" />
        <path
          className="wd-s-blue"
          style={{ strokeLinecap: 'butt' }}
          d="M4 10.5h1M6.5 10.5h5M4 12.5h1M6.5 12.5h5"
        />
      </>
    ),
  },

  // ---- Citations & Bibliography ----
  // Insert Citation: the scroll with the green + and the red cited line
  refCitation: {
    box: 32,
    body: () => <Scroll32 />,
    knock: plus32Knock,
    badge: plus32Badge,
  },
  // Citations pane: a closed book seen front-on, the page block a band along its foot
  refCitationsPane: {
    box: 32,
    body: () => (
      <>
        <path d="M8 2.5h17.5v27H8A1.5 1.5 0 0 1 6.5 28V4A1.5 1.5 0 0 1 8 2.5z" />
        <path d="M6.5 25.5h19" />
        <path style={GREY} d="M8.5 27.5h17" />
      </>
    ),
  },
  refCitationStyle: {
    box: 16,
    // a full open book, the brush over its right page with its blue head
    // down-left (solid handle, metal band, broad head)
    body: () => <OpenBook16 foot={13.5} />,
    // the brush's silhouette grown by about a unit
    knock: () => (
      <path
        transform="translate(.8 .8) scale(.9)"
        d="M13.9 0 16.5.7 16 5.3l-.4 2.2c.1 3-.9 6.4-3.8 8.5l-1.5-.2c-1.2-1.4-1.4-4.6-.9-6.9l1-3.2.6-2.3z"
      />
    ),
    badge: () => (
      <>
        <g transform="translate(.8 .8) scale(.9)">
          <path d="M14.9 1.4 13.7 4.6" style={{ strokeWidth: 1.8 }} />
          <path d="M12.9 4.4l2 .7-.6 1.8-2-.7z" />
          <path
            className="wd-f-blue"
            style={{ stroke: 'none' }}
            d="M12.2 6.6l2 .7c.1 2.8-.8 5.6-3.2 7.5-.6-2.8-.2-5.6 1.2-8.2z"
          />
        </g>
      </>
    ),
  },
  // Bibliography: an open book, a blue arrow led out from under the spine to the right
  refBibliography: {
    box: 16,
    body: () => (
      <>
        <OpenBook16 foot={13.5} />
      </>
    ),
    // the arrow grown by 1 unit
    knock: () => <path d="M6.5 12.5h4.6l.3-1.7 1.1-.7 3.8 3.4-3.8 3.4-1.1-.7-.3-1.7H6.5z" />,
    badge: () => <path className="wd-s-blue" d="M7.5 13.5h7M12.5 11.5l2 2-2 2" />,
  },

  // ---- Captions ----
  // Insert Caption: the page holding a picture, a single red caption line under it
  refCaption: {
    box: 32,
    body: () => (
      <>
        <Page32 />
        <rect
          className="wd-f-paper"
          style={{ stroke: 'none' }}
          x="9.5"
          y="13.5"
          width="13"
          height="9"
        />
        <path
          className="wd-f-blue-light"
          style={{ stroke: 'none' }}
          d="M9.5 22.5v-3l3.5-3.5 4 4 2-2 3.5 3.5v1z"
        />
        <path className="wd-s-blue-fill" d="M9.5 19.5l3.5-3.5 4 4 2-2 3.5 3.5" />
        <circle
          className="wd-f-orange-mark"
          cx="19.5"
          cy="16"
          r="1.25"
          style={{ stroke: 'none' }}
        />
        <rect x="9.5" y="13.5" width="13" height="9" />
        <path className="wd-s-red" style={{ strokeLinecap: 'butt' }} d="M10.5 25.5h11" />
      </>
    ),
  },
  // Table of Figures: the page with a long caption line, then four entries
  // each run out to a page number
  refTableOfFigures: {
    box: 32,
    body: () => (
      <>
        <Page32 />
        <path
          style={GREY}
          d="M10.5 10.5h8M10.5 14.5h6M18.5 14.5h3M10.5 18.5h6M18.5 18.5h3M10.5 22.5h6M18.5 22.5h3M10.5 26.5h6M18.5 26.5h3"
        />
      </>
    ),
  },
  // Cross-reference: a frame behind, a page in front at its lower right, a red mark on each
  refCrossRef: {
    box: 16,
    body: () => (
      <>
        {/* the back frame drawn only where it shows past the front page */}
        <path d="M6.5 11.5h-5v-10h9v3" />
        <rect x="6.5" y="4.5" width="8" height="10" />
        <path className="wd-s-red" style={{ strokeLinecap: 'butt' }} d="M3 5.5h2M8.5 9.5h4" />
      </>
    ),
  },

  // ---- Index ----
  // Mark Entry: a page with a red entry rule, the green + over its top-left corner
  refMarkEntry: {
    box: 32,
    body: () => (
      <>
        <Page32 />
        <path className="wd-s-red" style={{ strokeLinecap: 'butt' }} d="M10.5 19.5h11" />
      </>
    ),
    knock: plus32Knock,
    badge: plus32Badge,
  },
  // Insert Index: a page with two short columns of grey entries
  refIndex: {
    box: 16,
    body: () => (
      <>
        <Page16 />
        <path style={GREY} d="M5.5 8.5h3M10 8.5h2M5.5 11.5h3M10 11.5h2" />
      </>
    ),
  },

  // ---- Table of Authorities ----
  // Mark Citation: the same scroll as Insert Citation
  refMarkCitation: {
    box: 32,
    body: () => <Scroll32 />,
    knock: plus32Knock,
    badge: plus32Badge,
  },
  // Insert Table of Authorities: a page of grey entries, the red citation
  // scroll (in small) over its lower right, the page outline stopping short
  refTableOfAuthorities: {
    box: 16,
    body: () => (
      <>
        <g transform="translate(-2 0)">
          <Page16 />
        </g>
        <path style={GREY} d="M3.5 5.5h4M3.5 8.5h3M3.5 11.5h1.5" />
      </>
    ),
    // the scroll's rods and sheet, each grown by 1 unit
    knock: () => (
      <>
        <rect x="7.5" y="6.5" width="9" height="4" rx="2" />
        <rect x="7.5" y="9" width="7" height="5" />
        <rect x="4.5" y="12.5" width="10" height="4" rx="2" />
      </>
    ),
    badge: () => (
      <g className="wd-s-red">
        <path d="M8.5 9.5v4M13.5 9.5v4" />
        <rect x="8.5" y="7.5" width="7" height="2" rx="1" />
        <rect x="5.5" y="13.5" width="8" height="2" rx="1" />
        <path style={{ strokeLinecap: 'butt' }} d="M10 11.5h2.5" />
      </g>
    ),
  },
} satisfies Record<string, Glyph>
