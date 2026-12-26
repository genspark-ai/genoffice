import type { Glyph } from '../word-glyph'

/**
 * Glyphs the suite draws for commands Docs has no button for, on the same
 * grid, line and colour classes as Docs' own (word-glyph.tsx). They live
 * apart from index / design / layout / review, which hold Docs' drawings
 * unchanged and are checked against Docs' source (tests/office-glyphs.test.ts).
 */
/** text lines are drawn a step lighter than outlines (as in Docs' glyphs) */
const GREY = { opacity: 0.55 }

export const SUITE_GLYPHS = {
  // ---- Duplicate (16): one more of the selection in place ----
  // Not Copy (Docs' Fluent `copy`, which goes to the clipboard): a paper
  // object in front of the one it repeats, a green plus over its lower-right
  // corner. Docs has no Duplicate; drawn here for every app's "duplicate in
  // place" (HTML's element toolbar, Whiteboard's Duplicate) to take.
  duplicate: {
    box: 16,
    body: () => (
      <>
        <rect className="wd-f-shade" x="1.5" y="1.5" width="9" height="9" rx="1" />
        <rect className="wd-f-paper" x="5.5" y="5.5" width="9" height="9" rx="1" />
      </>
    ),
    knock: () => <path style={{ strokeWidth: 4 }} d="M12.5 9.5v6M9.5 12.5h6" />,
    badge: () => (
      <path className="wd-s-green" style={{ strokeWidth: 1.4 }} d="M12.5 10v5M10 12.5h5" />
    ),
  },
  // Date & Time on the 32 grid (Slides' big button): the same calendar with
  // its two ring tabs and the blue clock over its lower-right corner
  dateTime32: {
    box: 32,
    body: () => (
      <>
        <path className="wd-f-paper" d="M3.5 5.5h22v22h-22z" />
        <path d="M3.5 11.5h22M9.5 2.5v6M19.5 2.5v6" />
        <path
          style={{ opacity: 0.55 }}
          d="M7.5 15.5h2M12.5 15.5h2M17.5 15.5h2M7.5 19.5h2M12.5 19.5h2M7.5 23.5h2"
        />
      </>
    ),
    // the clock lies over the calendar's corner and hides it, with a gap
    knock: () => <circle cx="23" cy="23" r="9" />,
    badge: () => (
      <>
        <circle className="wd-f-paper wd-s-blue" cx="23" cy="23" r="7" />
        <path className="wd-s-blue" d="M23 18.5v4.5l3 2" />
      </>
    ),
  },
  // Object on the 32 grid (Slides' big button): the same two windows, the
  // front one with its blue title bar hiding the back one's corner
  object32: {
    box: 32,
    body: () => <rect className="wd-f-paper" x="2.5" y="3.5" width="20" height="17" />,
    knock: () => <rect x="9.5" y="11.5" width="20" height="17" />,
    badge: () => (
      <>
        <rect className="wd-f-paper" x="9.5" y="11.5" width="20" height="17" />
        <rect
          className="wd-f-blue"
          x="9.5"
          y="11.5"
          width="20"
          height="4"
          style={{ stroke: 'none' }}
        />
        <path style={{ opacity: 0.55 }} d="M12.5 19.5h14M12.5 22.5h14M12.5 25.5h9" />
      </>
    ),
  },
  // the same frame of bulleted lines on the 32 grid (Slides' big Outline View)
  viewOutline32: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper" x="3.5" y="3.5" width="25" height="25" />
        <path
          style={GREY}
          d="M7.5 10.5h2M12.5 10.5h12M7.5 16.5h2M12.5 16.5h9M7.5 22.5h2M12.5 22.5h12"
        />
      </>
    ),
  },

  // Header & Footer (32, Sheets' and Slides' Insert button): the dog-eared
  // page with an orange band at its head and one at its foot, one glyph as
  // Excel and PowerPoint share one. Docs has separate Header / Footer buttons.
  headerFooter: {
    box: 32,
    body: () => (
      <>
        <path className="wd-f-paper" d="M6.5 2.5h13l6 6v21h-19z" />
        <path d="M19.5 2.5v6h6" />
        <rect
          className="wd-f-orange-band"
          x="9.5"
          y="6.5"
          width="8"
          height="4"
          style={{ stroke: 'none' }}
        />
        <rect
          className="wd-f-orange-band"
          x="9.5"
          y="22.5"
          width="13"
          height="4"
          style={{ stroke: 'none' }}
        />
      </>
    ),
  },

  // ---- SmartArt Design (Slides): PowerPoint's Create Graphic / Reset
  // groups. Docs has no SmartArt, so these are drawn here on Docs' grid. ----
  // Add Shape (32): one more box of the diagram, a green + over its corner
  smartArtAddShape: {
    box: 32,
    body: () => (
      <>
        <path d="M11.5 11.5v5" />
        <rect className="wd-f-blue wd-s-blue" x="4.5" y="4.5" width="14" height="7" />
        <rect className="wd-f-blue-soft wd-s-blue" x="4.5" y="16.5" width="14" height="7" />
      </>
    ),
    knock: () => <path style={{ strokeWidth: 5.8 }} d="M23.5 16.5v12M17.5 22.5h12" />,
    badge: () => (
      <path className="wd-s-green" style={{ strokeWidth: 1.8 }} d="M23.5 17.5v10M18.5 22.5h10" />
    ),
  },
  // Reset Graphic (32): the diagram, a blue reset arrow over its corner
  smartArtReset: {
    box: 32,
    body: () => (
      <>
        <path d="M12.5 9.5v4M5.5 13.5h14M5.5 13.5v4M19.5 13.5v4" />
        <rect className="wd-f-blue wd-s-blue" x="8.5" y="3.5" width="8" height="6" />
        <rect className="wd-f-blue-soft wd-s-blue" x="2.5" y="17.5" width="7" height="6" />
        <rect className="wd-f-paper wd-s-green" x="15.5" y="17.5" width="7" height="6" />
      </>
    ),
    knock: () => <circle cx="24" cy="24" r="8.5" />,
    badge: () => (
      <path
        className="wd-s-blue"
        style={{ strokeWidth: 1.5 }}
        d="M29 24a5 5 0 1 1-1.5-3.6M27.8 17.2v3.4h-3.4"
      />
    ),
  },
  // Add Bullet (16): a bulleted line and a short one, a green + below them
  smartArtAddBullet: {
    box: 16,
    body: () => (
      <>
        <circle className="wd-f-blue-mark wd-s-blue" cx="3" cy="3.5" r="1" />
        <path d="M6.5 3.5h8" />
        <circle className="wd-f-blue-mark wd-s-blue" cx="3" cy="8.5" r="1" />
        <path style={GREY} d="M6.5 8.5h3" />
      </>
    ),
    knock: () => <path style={{ strokeWidth: 4 }} d="M12.5 9.5v6M9.5 12.5h6" />,
    badge: () => (
      <path className="wd-s-green" style={{ strokeWidth: 1.4 }} d="M12.5 10v5M10 12.5h5" />
    ),
  },
  // Text Pane (16): a window, its left pane of text lines beside the diagram
  smartArtTextPane: {
    box: 16,
    body: () => (
      <>
        <rect className="wd-f-paper" x="1.5" y="2.5" width="13" height="11" />
        <path d="M7.5 2.5v11" />
        <path style={GREY} d="M3.5 5.5h2M3.5 8h2M3.5 10.5h2" />
        <rect className="wd-f-blue-soft wd-s-blue" x="9.5" y="5.5" width="3" height="5" />
      </>
    ),
  },
  // Right to Left (16): the diagram's two boxes, a blue arrow running leftwards
  smartArtRightToLeft: {
    box: 16,
    body: () => (
      <>
        <rect className="wd-f-paper" x="1.5" y="9.5" width="5" height="5" />
        <rect className="wd-f-blue-soft wd-s-blue" x="9.5" y="9.5" width="5" height="5" />
        <path className="wd-s-blue" d="M14.5 4.5h-12M5 2 2.5 4.5 5 7" />
      </>
    ),
  },
  // Move Up / Move Down (16): the picked (blue) box and its neighbour, a blue
  // arrow saying which way it goes in the order
  smartArtMoveBefore: {
    box: 16,
    body: () => (
      <>
        <path className="wd-s-blue" d="M4.5 14.5v-12M2 5l2.5-2.5L7 5" />
        <rect className="wd-f-blue-soft wd-s-blue" x="9.5" y="2.5" width="5" height="4" />
        <rect className="wd-f-paper" x="9.5" y="9.5" width="5" height="4" />
      </>
    ),
  },
  smartArtMoveAfter: {
    box: 16,
    body: () => (
      <>
        <path className="wd-s-blue" d="M4.5 1.5v12M2 11l2.5 2.5L7 11" />
        <rect className="wd-f-paper" x="9.5" y="2.5" width="5" height="4" />
        <rect className="wd-f-blue-soft wd-s-blue" x="9.5" y="9.5" width="5" height="4" />
      </>
    ),
  },
  // Layout (16, the org chart's branch layout): one box over two
  smartArtLayout: {
    box: 16,
    body: () => (
      <>
        <path d="M8 5.5v2.5M3.5 8h9M3.5 8v2.5M12.5 8v2.5" />
        <rect className="wd-f-blue wd-s-blue" x="5.5" y="1.5" width="5" height="4" />
        <rect className="wd-f-paper" x="1.5" y="10.5" width="4" height="4" />
        <rect className="wd-f-paper" x="10.5" y="10.5" width="4" height="4" />
      </>
    ),
  },

  // ---- object / chart / picture tools shared by Slides, Sheets and PDF ----
  // Delete (32): a bin with its lid and two slats (Sheets' Delete Chart /
  // Delete Shape, PDF's Delete field). Small slots wear Fluent's `delete`.
  delete32: {
    box: 32,
    body: () => (
      <>
        <path
          className="wd-f-paper"
          d="M7.5 9.5l1.4 18.1a1.5 1.5 0 0 0 1.5 1.4h11.2a1.5 1.5 0 0 0 1.5-1.4l1.4-18.1z"
        />
        <path d="M4.5 9.5h23M12.5 9.5v-3a1 1 0 0 1 1-1h5a1 1 0 0 1 1 1v3M13.5 14v10.5M18.5 14v10.5" />
      </>
    ),
  },
  // Chart Design ▸ Switch Row/Column (32): a blue row of cells and a column of
  // cells, two arrows trading places
  switchRowCol: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-blue-soft wd-s-blue" x="2.5" y="3.5" width="15" height="5" />
        <path className="wd-s-blue" d="M7.5 3.5v5M12.5 3.5v5" />
        <rect className="wd-f-paper" x="23.5" y="13.5" width="5" height="15" />
        <path d="M23.5 18.5h5M23.5 23.5h5" />
        <path className="wd-s-blue" d="M20.5 6h2.5a3 3 0 0 1 3 3v2M23.5 8.5l2.5 2.5 2.5-2.5" />
        <path d="M20.5 26h-11a3 3 0 0 1-3-3v-11M4 14.5l2.5-2.5 2.5 2.5" />
      </>
    ),
  },
  // Alt Text (32): the picture (sky, mountain, sun), a text card describing it
  // over its lower right
  altText: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="3.5" width="21" height="17" />
        <path
          className="wd-f-blue-light"
          style={{ stroke: 'none' }}
          d="M2.5 16.42l5.46-5.61 5.46 5.61 3.15-3.23 6.93 7.31H2.5z"
        />
        <path className="wd-s-blue-fill" d="M2.5 16.42l5.46-5.61 5.46 5.61 3.15-3.23 6.93 7.31" />
        <circle
          className="wd-f-orange-mark"
          style={{ stroke: 'none' }}
          cx="17.62"
          cy="7.92"
          r="2.04"
        />
        <rect x="2.5" y="3.5" width="21" height="17" />
      </>
    ),
    knock: () => <rect x="13.5" y="15.5" width="18.5" height="16.5" />,
    badge: () => (
      <>
        <rect className="wd-f-paper" x="15.5" y="17.5" width="14" height="12" />
        <path className="wd-s-blue" d="M18.5 21.5h8" />
        <path style={GREY} d="M18.5 25.5h6" />
      </>
    ),
  },
  // Crop (32): the two crop corners crossing, the kept area soft blue between them
  crop: {
    box: 32,
    body: () => (
      <>
        <rect
          className="wd-f-blue-soft"
          style={{ stroke: 'none' }}
          x="9.5"
          y="9.5"
          width="13"
          height="13"
        />
        <path d="M9.5 2.5v20h20M2.5 9.5h20v20" />
      </>
    ),
  },
} satisfies Record<string, Glyph>
