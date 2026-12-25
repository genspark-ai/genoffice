import type { Glyph } from '@genoffice/ui/word-glyph'

/**
 * Layout tab glyphs. Composition, colour and placement follow Word for Mac so
 * the buttons are recognised at a glance; the drawing itself is ours: the
 * shared page silhouette (`M6.5 2.5h13l6 6v21h-19z`), outlines that stay
 * whole, plain even line rhythm and our own construction of the pointer, arch
 * and triangles (see word-icons.tsx for the grid and colour classes).
 */
export const LAYOUT_GLYPHS = {
  // ---- Page Setup ----
  // Text Direction: two long down-arrows, a short one at the lower right, a
  // blue A above it
  layoutTextDirection: {
    box: 32,
    body: () => (
      <>
        <path d="M5.5 2.5v27M2.5 26.5l3 3 3-3M13.5 2.5v27M10.5 26.5l3 3 3-3M23.5 18.5v11M20.5 26.5l3 3 3-3" />
        <path className="wd-s-blue" d="M18.5 14.5l5-12 5 12M20.2 10.5h6.6" />
      </>
    ),
  },
  // Margins: our page with blue margin guides crossing it edge to edge
  layoutMargins: {
    box: 32,
    body: () => (
      <>
        <path className="wd-f-paper" d="M6.5 2.5h13l6 6v21h-19z" />
        <path className="wd-s-blue" d="M10.5 3v26M21.5 10V29M7 11.5h18M7 25.5h18" />
        {/* the right guide starts below the fold, clear of its lines */}
        <path d="M6.5 2.5h13l6 6v21h-19z" />
        <path d="M19.5 2.5v6h6" />
      </>
    ),
  },
  // Orientation: a portrait page behind, a landscape page in front at lower right
  layoutOrientation: {
    box: 32,
    body: () => (
      <>
        <path className="wd-f-paper" d="M4.5 3.5h9l4 4v16h-13z" />
        <path d="M13.5 3.5v4h4" />
      </>
    ),
    // the landscape page hides the portrait page behind it
    knock: () => <path d="M10.5 15.5h15l4 4v9h-19z" />,
    badge: () => (
      <>
        <path className="wd-f-paper" d="M10.5 15.5h15l4 4v9h-19z" />
        <path d="M25.5 15.5v4h4" />
      </>
    ),
  },
  // Size: our page with blue dimension bars along its top and left
  layoutSize: {
    box: 32,
    body: () => (
      <>
        <path className="wd-f-paper" d="M9.5 7.5h11l5 5v17h-16z" />
        <path d="M20.5 7.5v5h5" />
        <path className="wd-s-blue" d="M9.5 3.5h16M9.5 2v3M25.5 2v3M5.5 7.5v22M4 7.5h3M4 29.5h3" />
      </>
    ),
  },
  // Columns: our page set in two columns of evenly spaced blue lines
  layoutColumns: {
    box: 32,
    body: () => (
      <>
        <path className="wd-f-paper" d="M6.5 2.5h13l6 6v21h-19z" />
        <path d="M19.5 2.5v6h6" />
        <path
          className="wd-s-blue"
          d="M10.5 11.5h4.5M10.5 15.5h4.5M10.5 19.5h4.5M10.5 23.5h4.5M17 11.5h4.5M17 15.5h4.5M17 19.5h4.5M17 23.5h4.5"
        />
      </>
    ),
  },
  // Breaks: the foot of one page and the head of the next, a blue dashed
  // break between (same drawing as Insert > Page Break)
  layoutBreaks: {
    box: 32,
    body: () => (
      <>
        <path
          className="wd-f-paper"
          d="M6.5 2.5v8h19v-8M6.5 29.5v-8h19v8"
          style={{ stroke: 'none' }}
        />
        <path d="M6.5 2.5v8h19v-8M6.5 29.5v-8h19v8" />
        <path className="wd-s-blue" style={{ strokeDasharray: '2 1.5' }} d="M3.5 16h25" />
      </>
    ),
  },
  // Line Numbers: a blue 1 over a 2, each followed by a short dash
  layoutLineNumbers: {
    box: 16,
    body: () => (
      <>
        <g className="wd-s-blue">
          <path d="M4 3.2 5.6 2v5" />
          <path d="M3.6 10.2a1.7 1.7 0 0 1 3.4.1c0 1.5-3.4 2.4-3.4 4.2h3.6" />
        </g>
        <path d="M10.5 4.5h3M10.5 11.5h3" />
      </>
    ),
  },
  // ---- Paragraph (Indent / Spacing fields): Word's 16px row glyphs - grey
  // text lines with a blue arrow saying which way the field moves them ----
  layoutIndentLeft: {
    box: 16,
    body: () => (
      <>
        <path d="M1.5 2.5h13M8.5 6.2h6M8.5 9.8h6M1.5 13.5h13" />
        <path className="wd-s-blue" d="M1.5 8h5M4.7 6.2 6.5 8l-1.8 1.8" />
      </>
    ),
  },
  layoutIndentRight: {
    box: 16,
    body: () => (
      <>
        <path d="M1.5 2.5h13M1.5 6.2h6M1.5 9.8h6M1.5 13.5h13" />
        <path className="wd-s-blue" d="M14.5 8h-5M11.3 6.2 9.5 8l1.8 1.8" />
      </>
    ),
  },
  layoutSpaceBefore: {
    box: 16,
    body: () => (
      <>
        <path
          className="wd-s-blue"
          d="M3.5 1.5v6M1.8 3.2 3.5 1.5l1.7 1.7M1.8 5.8l1.7 1.7 1.7-1.7"
        />
        <path d="M7.5 2.5h7M7.5 6.5h7M1.5 10.5h13M1.5 14h13" />
      </>
    ),
  },
  layoutSpaceAfter: {
    box: 16,
    body: () => (
      <>
        <path d="M1.5 2h13M1.5 5.5h13M7.5 9.5h7M7.5 13.5h7" />
        <path
          className="wd-s-blue"
          d="M3.5 8.5v6M1.8 10.2 3.5 8.5l1.7 1.7M1.8 12.8l1.7 1.7 1.7-1.7"
        />
      </>
    ),
  },
  // Hyphenation: "bc" on the line, a superscript "a-" above the c
  layoutHyphenation: {
    box: 16,
    body: () => (
      <>
        <circle cx="9.6" cy="5" r="2" />
        <path d="M11.6 3v4M12.9 4.5h2" />
        <path d="M2.5 7.5v8" />
        <circle cx="4.8" cy="13" r="2.3" />
        <path d="M13.4 11.2a2.4 2.4 0 1 0 0 3.6" />
      </>
    ),
  },

  // ---- Arrange ----
  // Position: our page with a small picture at the upper right, two short
  // lines beside it and text below
  arrangePosition: {
    box: 32,
    body: () => (
      <>
        <path className="wd-f-paper" d="M6.5 2.5h13l6 6v21h-19z" />
        <path d="M19.5 2.5v6h6" />
        <rect className="wd-f-blue-soft" x="13.5" y="10.5" width="9" height="7" />
        <path className="wd-s-blue" d="M13.5 17.5l3-3 2.5 2.5 1-1 2.5 1.5" />
        <path d="M9.5 11.5h2M9.5 14.5h2M9.5 20.5h13M9.5 23.5h13M9.5 26.5h13" />
      </>
    ),
  },
  // Wrap Text: blue lines running above and below a grey arch and breaking
  // around it at either side
  arrangeWrap: {
    box: 32,
    body: () => (
      <>
        <path
          className="wd-s-blue"
          d="M2.5 5.5h27M2.5 11.5h5M24.5 11.5h5M2.5 17.5h5M24.5 17.5h5M2.5 23.5h5M24.5 23.5h5M2.5 29.5h27"
        />
        <path
          className="wd-f-shade"
          d="M9.5 24.5V19a6.5 6.5 0 0 1 13 0v5.5H19V19a3 3 0 0 0-6 0v5.5z"
        />
      </>
    ),
  },
  // Bring Forward: a tan square in front of a white one
  arrangeForward: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper" x="12.5" y="12.5" width="16" height="16" />
        <rect className="wd-f-tan" x="3.5" y="3.5" width="17" height="17" />
      </>
    ),
  },
  // Send Backward: a tan square tucked behind a white one
  arrangeBackward: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-tan" x="3.5" y="3.5" width="17" height="17" />
      </>
    ),
    // the front square hides the tan one behind it
    knock: () => <rect x="12.5" y="12.5" width="16" height="16" />,
    badge: () => <rect className="wd-f-paper" x="12.5" y="12.5" width="16" height="16" />,
  },
  // Selection Pane: a white box in front of a tan one, a pointer clicking
  // where they meet
  arrangeSelectionPane: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-tan" x="12.5" y="3.5" width="16" height="17" />
      </>
    ),
    // the white box and the pointer hide the tan box behind them
    knock: () => (
      <>
        <rect x="3.5" y="15.5" width="16" height="13" />
        <path d="M18.5 12.5l9 9H23l2.5 5-2 1-2.5-5-2.5 3z" />
      </>
    ),
    badge: () => (
      <>
        {/* the box outline stops where the pointer covers it */}
        <path d="M18 15.5H3.5v13h16v-3.6" />
        <path className="wd-f-paper" d="M18.5 12.5l9 9H23l2.5 5-2 1-2.5-5-2.5 3z" />
      </>
    ),
  },
  // Align: two bars pushed against a left guide, a blue arrow pointing back at it
  arrangeAlign: {
    box: 32,
    body: () => (
      <>
        <path d="M2.5 2.5v27" />
        <rect className="wd-f-paper" x="4.5" y="3.5" width="11" height="6" />
        <rect className="wd-f-paper" x="4.5" y="12.5" width="24" height="6" />
        <path className="wd-s-blue" d="M15.5 25.5h-10M8.5 22.5l-3 3 3 3" />
      </>
    ),
  },
  // Group: two overlapping squares framed by selection handles at the corners
  arrangeGroup: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper" x="7.5" y="7.5" width="12" height="12" />
        <g className="wd-f-shade">
          <rect x="3.5" y="3.5" width="3" height="3" />
          <rect x="25.5" y="3.5" width="3" height="3" />
          <rect x="3.5" y="25.5" width="3" height="3" />
          <rect x="25.5" y="25.5" width="3" height="3" />
        </g>
      </>
    ),
    // the front square hides the one behind it
    knock: () => <rect x="12.5" y="12.5" width="12" height="12" />,
    badge: () => <rect className="wd-f-paper" x="12.5" y="12.5" width="12" height="12" />,
  },
  // Rotate: a right triangle and its mirror image, a blue curved arrow
  // sweeping over the left one towards the right
  arrangeRotate: {
    box: 32,
    body: () => (
      <>
        <path className="wd-f-paper" d="M3.5 26.5h12v-12z" />
        {/* the mirror stops a unit inside the box edge */}
        <path className="wd-f-shade" d="M17.5 26.5v-12l12 12z" />
        <path className="wd-s-blue" d="M5.5 13.5c0-5 3.5-8.5 8.5-8.5h4.5M15.5 2l3 3-3 3" />
      </>
    ),
  },
} satisfies Record<string, Glyph>
