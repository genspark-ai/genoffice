import { WordGlyph, type Glyph } from '@genoffice/ui/word-glyph'
import { SHARED_GLYPHS, type SharedGlyphName } from '@genoffice/ui/shared-glyphs'

/**
 * The PDF ribbon's own hand-drawn glyphs: the PDF-only commands (page
 * organisation, redaction, form fields, signing, markup tools Docs has no
 * button for). A command Docs also has wears Docs' drawing instead, taken from
 * @genoffice/ui/shared-glyphs through `DocsGlyph` below; nothing here copies a
 * Docs drawing. They follow the Docs ribbon's drawing rules (packages/ui
 * RIBBON-SPEC.md, word-glyph.tsx): a 32-unit box on big buttons and a
 * 16-unit box in menus, one 1px round-capped line in currentColor, paper
 * filled with .wd-f-paper, colour only from the --wd-ico-* classes, and a
 * corner mark drawn as a `badge` with `knock` clearing the outline round it
 * (never a white shape over the line). Page-based glyphs share Docs' dog-eared
 * page so they line up with the Docs and Sheets ribbons.
 */

/** Docs' shared page (word-icons*.tsx), 32-unit box */
const PAGE = 'M6.5 2.5h13l6 6v21h-19z'
const FOLD = 'M19.5 2.5v6h6'
/** a smaller page for two-page compositions */
const PAGE_S = (x: number, y: number) => `M${x} ${y}h9l4 4v15h-13z`
const FOLD_S = (x: number, y: number) => `M${x + 9} ${y}v4h4`
/** text lines are a step lighter than outlines (Docs' GREY) */
const GREY = { opacity: 0.55 }
/** badge strokes share Docs' New Comment + weight */
const MARK = { strokeWidth: 1.8 }

function Page() {
  return (
    <>
      <path className="wd-f-paper" d={PAGE} />
      <path d={FOLD} />
    </>
  )
}

/** the clearance round a stroked mark: the same path, 2 units wider each side */
function Clear({ d, w = 1.8, solid }: { d: string; w?: number; solid?: boolean }) {
  return <path style={{ fill: solid ? undefined : 'none', strokeWidth: w + 4 }} d={d} />
}

/** Docs' Insert ▸ Pictures, the whole drawing (SHARED_GLYPHS.picture) */
function Picture() {
  return (
    <>
      <rect className="wd-f-paper" x="2.5" y="5.5" width="27" height="21" />
      <path
        className="wd-f-blue-light"
        style={{ stroke: 'none' }}
        d="M2.5 26.5v-5l7-7 7 7 4-4 9 9z"
      />
      <path className="wd-s-blue-fill" d="M2.5 21.5l7-7 7 7 4-4 9 9" />
      <circle className="wd-f-orange-mark" cx="22" cy="11" r="2.5" style={{ stroke: 'none' }} />
      <rect x="2.5" y="5.5" width="27" height="21" />
    </>
  )
}

/** the edit pencil laid over a glyph's lower-right corner */
const PENCIL = 'M27.5 15.5l3 3-9.5 9.5-4 1 1-4z'
/** the same pencil over a glyph's upper-right corner (Sign) */
const PEN_TR = 'M27.5 3.5l3 3-9.5 9.5-4 1 1-4z'
/** the AI sparkle over a page's lower-right corner */
const SPARKLE_BR = 'M25 18.5c.5 3 2 4.5 5 5-3 .5-4.5 2-5 5-.5-3-2-4.5-5-5 3-.5 4.5-2 5-5z'

// badge marks over a page's lower-right corner
const PLUS_BR = 'M24 18.5v11M18.5 24h11'
const CROSS_BR = 'M20 20l8 8M28 20l-8 8'
const DOWN_BR = 'M24 17.5v11M20 24.5l4 4 4-4'
// the rotation arrows: clockwise over the lower-right corner, round (24, 24),
// and its mirror image over the lower-left one, round (8, 24)
const ROT_CW = 'M29.5 24a5.5 5.5 0 1 1-1.6-3.9M27.9 16.6v3.5h-3.5'
const ROT_CCW = 'M2.5 24a5.5 5.5 0 1 0 1.6-3.9M4.1 16.6v3.5h3.5'

function RotateMark({ d }: { d: string }) {
  return <path className="wd-s-blue" style={{ strokeWidth: 1.5 }} d={d} />
}
function RotateClear({ d, cx }: { d: string; cx: number }) {
  return (
    <>
      <circle cx={cx} cy="24" r="7.5" />
      <Clear w={1.5} d={d} />
    </>
  )
}

export const PDF_GLYPHS = {
  // ---- Home / Annotate ▸ text markup ----
  // Squiggly underline: a "T" over a blue wavy line (Fluent has no squiggle)
  squiggly: {
    box: 32,
    body: () => (
      <>
        <path d="M9.5 4.5h13M16 4.5v17" />
        <path className="wd-s-blue" d="M4.5 27c2-3 4-3 6 0s4 3 6 0 4-3 6 0 4 3 6 0" />
      </>
    ),
  },
  // Edit Text: a "T" with a pencil laid over its lower right (Acrobat's Edit
  // Text and Images composition, our pencil)
  editText: {
    box: 32,
    body: () => <path d="M3.5 4.5h17M12 4.5v20M8.5 24.5h7" />,
    knock: () => <Clear solid w={1} d="M27 12.5l3 3-11 11-4 1 1-4z" />,
    badge: () => (
      <>
        <path className="wd-f-paper wd-s-blue" d="M27 12.5l3 3-11 11-4 1 1-4z" />
        <path className="wd-s-blue" d="M24.5 15l3 3" />
      </>
    ),
  },
  rect: {
    box: 32,
    body: () => <rect className="wd-f-paper" x="3.5" y="7.5" width="25" height="17" />,
  },
  ellipse: {
    box: 32,
    body: () => <ellipse className="wd-f-paper" cx="16" cy="16" rx="12.5" ry="9" />,
  },
  arrow: {
    box: 32,
    body: () => <path d="M4.5 27.5l22-22M14.5 5.5h12v12" />,
  },
  polygon: {
    box: 32,
    body: () => <path className="wd-f-paper" d="M16 3.5l12.5 9-4.8 15H8.3l-4.8-15z" />,
  },
  // Insert text mark: the proofreader's caret under a text line
  caret: {
    box: 32,
    body: () => (
      <>
        <path style={GREY} d="M3.5 12.5h25" />
        <path className="wd-s-blue" d="M9.5 26.5l6.5-11 6.5 11" />
      </>
    ),
  },
  // Redact: a page whose middle lines are blacked out
  redact: {
    box: 32,
    body: () => (
      <>
        <Page />
        <path style={GREY} d="M10.5 11.5h11M10.5 23.5h11" />
        <rect
          x="9.5"
          y="15"
          width="13"
          height="5"
          style={{ fill: 'currentColor', stroke: 'none' }}
        />
      </>
    ),
  },
  // Find & Redact: the redacted page with a magnifier over its lower right
  redactFind: {
    box: 32,
    body: () => (
      <>
        <Page />
        <path style={GREY} d="M10.5 9.5h11" />
        <rect
          x="9.5"
          y="13"
          width="13"
          height="4"
          style={{ fill: 'currentColor', stroke: 'none' }}
        />
      </>
    ),
    knock: () => (
      <>
        <circle cx="21" cy="22" r="7.5" />
        <Clear w={2.2} d="M25.5 26.5l4 4" />
      </>
    ),
    badge: () => (
      <g className="wd-s-blue">
        <circle className="wd-f-paper" cx="21" cy="22" r="5.5" />
        <path style={{ strokeWidth: 2.2 }} d="M25.5 26.5l4 4" />
      </g>
    ),
  },
  // Seal: a rubber stamp over its imprint line
  seal: {
    box: 32,
    body: () => (
      <>
        <path
          className="wd-f-paper"
          d="M12.5 3.5h7v4c0 3-2 4-2 7.5h7.5a2 2 0 0 1 2 2v5h-22v-5a2 2 0 0 1 2-2H14.5c0-3.5-2-4.5-2-7.5z"
        />
        <path className="wd-s-red" d="M5.5 27.5h21" />
      </>
    ),
  },
  // Colour of the drawn line: a pencil over a bar of the chosen colour. The bar
  // is part of the drawing, so the two keep their gap at every size
  drawColor: {
    box: 32,
    body: (accent) => (
      <>
        <g transform="translate(8.5 21.5) rotate(45)">
          <path
            className="wd-f-paper"
            d="M0 0-3.5-6.5v-15a1.5 1.5 0 0 1 1.5-1.5h4a1.5 1.5 0 0 1 1.5 1.5v15z"
          />
          <path d="M-3.5-6.5h7M-3.5-19h7" />
          <path style={{ fill: 'currentColor', stroke: 'none' }} d="M-1.3-2.4h2.6L0 0z" />
        </g>
        <rect
          x="3.5"
          y="25.5"
          width="25"
          height="4"
          style={{ fill: accent, stroke: 'var(--pdf-swatch-ring)' }}
        />
      </>
    ),
  },
  // Edit Image: Docs' Insert ▸ Pictures (the same picture, full size), a
  // blue pencil laid over its lower-right corner as Edit Text's
  editImage: {
    box: 32,
    body: () => <Picture />,
    knock: () => <Clear solid w={1} d={PENCIL} />,
    badge: () => (
      <>
        <path className="wd-f-paper wd-s-blue" d={PENCIL} />
        <path className="wd-s-blue" d="M25 18l3 3" />
      </>
    ),
  },
  // Edit Text (the selection bar's, on a text box already placed): Docs' Text
  // Box (the frame and A Insert Text and Add Text wear), a blue pencil over its
  // lower-right corner - Insert adds a new run, this one changes the words of
  // one already on the page (PF-4: the first two share, this one is its own)
  editFormText: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper wd-s-blue" x="4.5" y="4.5" width="23" height="23" />
        <path className="wd-s-blue" d="M11 23 16 9l5 14M12.8 18.5h6.4" />
      </>
    ),
    knock: () => <Clear solid w={1} d={PENCIL} />,
    badge: () => (
      <>
        <path className="wd-f-paper wd-s-blue" d={PENCIL} />
        <path className="wd-s-blue" d="M25 18l3 3" />
      </>
    ),
  },
  // ---- Pages ▸ rotate ----
  // the page, a rotation arrow over the corner it turns towards
  rotateLeft: {
    box: 32,
    body: () => (
      <>
        <Page />
        <path style={GREY} d="M10.5 11.5h11M14.5 15.5h7" />
      </>
    ),
    knock: () => <RotateClear d={ROT_CCW} cx={8} />,
    badge: () => <RotateMark d={ROT_CCW} />,
  },
  rotateRight: {
    box: 32,
    body: () => (
      <>
        <Page />
        <path style={GREY} d="M10.5 11.5h11M10.5 15.5h7" />
      </>
    ),
    knock: () => <RotateClear d={ROT_CW} cx={24} />,
    badge: () => <RotateMark d={ROT_CW} />,
  },
  // Rotate all pages: a second page behind the first, the clockwise arrow
  rotateAll: {
    box: 32,
    body: () => (
      <>
        <path className="wd-f-paper" d="M9.5 25.5h-4v-23h10.5l4 4" />
        <path className="wd-f-paper" d="M9.5 6.5h10.5l5.5 5.5v17.5h-16z" />
        <path d="M20 6.5v5.5h5.5" />
        <path style={GREY} d="M13 15.5h4" />
      </>
    ),
    knock: () => <RotateClear d={ROT_CW} cx={24} />,
    badge: () => <RotateMark d={ROT_CW} />,
  },
  // ---- Pages ▸ insert / delete / extract / replace ----
  deletePage: {
    box: 32,
    body: () => (
      <>
        <Page />
        <path style={GREY} d="M10.5 11.5h11M10.5 15.5h7" />
      </>
    ),
    knock: () => <Clear d={CROSS_BR} />,
    badge: () => <path className="wd-s-red" style={MARK} d={CROSS_BR} />,
  },
  extractPage: {
    box: 32,
    body: () => (
      <>
        <Page />
        <path style={GREY} d="M10.5 11.5h11M10.5 15.5h7" />
      </>
    ),
    knock: () => <Clear d={DOWN_BR} />,
    badge: () => <path className="wd-s-blue" style={MARK} d={DOWN_BR} />,
  },
  // Insert from file: the page with a green + (a page from a PDF)
  insertPdf: {
    box: 32,
    body: () => (
      <>
        <Page />
        <path style={GREY} d="M10.5 11.5h11M10.5 15.5h7" />
      </>
    ),
    knock: () => <Clear d={PLUS_BR} />,
    badge: () => <path className="wd-s-green" style={MARK} d={PLUS_BR} />,
  },
  // Replace: a front page swapping places with the one behind, a blue arrow
  replacePages: {
    box: 32,
    body: () => (
      <>
        <path className="wd-f-paper" d={PAGE_S(3.5, 3.5)} />
        <path d={FOLD_S(3.5, 3.5)} />
      </>
    ),
    knock: () => <path d="M14 11h13.5l4.5 4.5v16h-18z" />,
    badge: () => (
      <>
        <path className="wd-f-paper" d={PAGE_S(15.5, 12.5)} />
        <path d={FOLD_S(15.5, 12.5)} />
        <path className="wd-s-blue" d="M20 20.5h6M24 18.5l2 2-2 2" />
      </>
    ),
  },
  // Reduce file size: a page with two arrows pressing in from top and bottom
  reduce: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper" x="7.5" y="10.5" width="17" height="11" />
        <path style={GREY} d="M10.5 14.5h11M10.5 17.5h7" />
        <path className="wd-s-blue" d="M16 2.5v5M13 5l3 3 3-3M16 29.5v-5M13 27l3-3 3 3" />
      </>
    ),
  },
  // Bates numbering: the page with a blue # (Docs' Page Number figure)
  bates: {
    box: 32,
    body: () => (
      <>
        <Page />
        <path className="wd-s-blue" d="M14.5 17.5l-1.5 9M18.5 17.5l-1.5 9M11.5 20h9M11 24h9" />
        <path style={GREY} d="M10.5 9.5h9" />
      </>
    ),
  },
  // ---- Pages ▸ organise ----
  // Reverse order: two pages, numbered arrows running both ways
  reversePages: {
    box: 32,
    body: () => (
      <>
        <path className="wd-f-paper" d="M2.5 7.5h8l3 3v12h-11z" />
        <path d="M10.5 7.5v3h3" />
        <path className="wd-f-paper" d="M18.5 7.5h8l3 3v12h-11z" />
        <path d="M26.5 7.5v3h3" />
        <path
          className="wd-s-blue"
          d="M8.5 4h15M21 1.5l2.5 2.5L21 6.5M23.5 27.5h-15M11 25l-2.5 2.5L11 30"
        />
      </>
    ),
  },
  // Split document: one page cut into two, a blue dashed cut between them
  splitPdf: {
    box: 32,
    body: () => (
      <>
        <path className="wd-f-paper" d="M2.5 5.5h11v21h-11z" />
        <path className="wd-f-paper" d="M18.5 5.5h7l4 4v17h-11z" />
        <path d="M25.5 5.5v4h4" />
        <path className="wd-s-blue" style={{ strokeDasharray: '2 1.5' }} d="M16 2.5v27" />
      </>
    ),
  },
  // Combine files: two pages joined into one, blue arrows meeting
  mergePdf: {
    box: 32,
    body: () => (
      <>
        <path className="wd-f-paper" d="M2.5 6.5h8v19h-8z" />
        <path className="wd-f-paper" d="M21.5 6.5h8v19h-8z" />
        <path
          className="wd-s-blue"
          d="M12.5 16h7M13.5 12.5L17 16l-3.5 3.5M18.5 12.5L15 16l3.5 3.5"
        />
      </>
    ),
  },
  // Pages per sheet: one page holding four
  mergePages: {
    box: 32,
    body: () => (
      <>
        <Page />
        <g className="wd-s-blue">
          <rect x="9.5" y="11.5" width="5.5" height="7" />
          <rect x="17" y="11.5" width="5.5" height="7" />
          <rect x="9.5" y="20.5" width="5.5" height="6" />
          <rect x="17" y="20.5" width="5.5" height="6" />
        </g>
      </>
    ),
  },
  // Split pages: a page cut down its middle, arrows pulling the halves apart
  splitPages: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper" x="6.5" y="4.5" width="19" height="23" />
        <path className="wd-s-blue" style={{ strokeDasharray: '2 1.5' }} d="M16 4.5v23" />
        <path
          className="wd-s-blue"
          d="M13 16H2.5M5 13.5 2.5 16 5 18.5M19 16h10.5M27 13.5l2.5 2.5-2.5 2.5"
        />
      </>
    ),
  },
  // ---- View ----
  // Page thumbnails: a pane of small pages down the left of a window
  thumbs: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="4.5" width="27" height="23" />
        <path d="M11.5 4.5v23" />
        <rect className="wd-s-blue" x="5" y="7.5" width="4" height="5" />
        <rect x="5" y="15" width="4" height="5" />
        <path style={GREY} d="M14.5 9.5h12M14.5 13.5h12M14.5 17.5h8" />
      </>
    ),
  },
  // Bookmarks: the window with an indented outline pane (Docs' Navigation pane)
  outline: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="4.5" width="27" height="23" />
        <path d="M13.5 4.5v23" />
        <path className="wd-s-blue" d="M5 9.5h6" />
        <path d="M7 13.5h4M7 17.5h4M5 21.5h6" />
        <path style={GREY} d="M16.5 9.5h10M16.5 13.5h10M16.5 17.5h7" />
      </>
    ),
  },
  singlePage: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper" x="7.5" y="3.5" width="17" height="25" />
        <path style={GREY} d="M11 8.5h10M11 12.5h10M11 16.5h10M11 20.5h10M11 24.5h6" />
      </>
    ),
  },
  // Show recognized text (the text-edit bar's toggle): a line of text over a
  // blue dashed layer - it shows or hides the invisible text OCR laid on the
  // page; a 16 glyph for the bar's 22px plates
  revealText: {
    box: 16,
    body: () => (
      <>
        <path d="M3 2.5h7M6.5 2.5v6" />
        <path
          className="wd-s-blue"
          style={{ strokeDasharray: '1.5 1.5' }}
          d="M1.5 11.5h13M1.5 14.5h9"
        />
      </>
    ),
  },
  // Select region for AI: a dashed region, the AI sparkle at its corner
  aiRegion: {
    box: 32,
    body: () => <path style={{ strokeDasharray: '2.5 2' }} d="M3.5 3.5h25v25h-25z" />,
    knock: () => (
      <Clear
        solid
        w={1.5}
        d="M24 16c.6 3.5 2.5 5.4 6 6-3.5.6-5.4 2.5-6 6-.6-3.5-2.5-5.4-6-6 3.5-.6 5.4-2.5 6-6z"
      />
    ),
    badge: () => (
      <path
        className="wd-s-ai"
        style={{ strokeWidth: 1.5 }}
        d="M24 16c.6 3.5 2.5 5.4 6 6-3.5.6-5.4 2.5-6 6-.6-3.5-2.5-5.4-6-6 3.5-.6 5.4-2.5 6-6z"
      />
    ),
  },
  // ---- Annotate ▸ AI ----
  // AI Review Summary: the marked-up page (Docs' Review changes page, its red
  // markup lines), the AI sparkle over its lower right. It summarizes the
  // review - the notes and markups - not the document's text, so it is not
  // Home's AI Summarize glyph (PF-4: two different inputs, two glyphs)
  aiSummary: {
    box: 32,
    body: () => (
      <>
        <Page />
        <path className="wd-s-red" d="M10.5 10.5h11M10.5 14.5h11M10.5 18.5h5" />
      </>
    ),
    knock: () => <Clear solid w={1.5} d={SPARKLE_BR} />,
    badge: () => <path className="wd-s-ai" style={{ strokeWidth: 1.5 }} d={SPARKLE_BR} />,
  },
  // ---- Fill Form ----
  // AI fill: a form page with the AI sparkle over its lower right
  formAiFill: {
    box: 32,
    body: () => (
      <>
        <Page />
        <rect style={GREY} x="10.5" y="11.5" width="11" height="3" />
        <rect style={GREY} x="10.5" y="17.5" width="7" height="3" />
      </>
    ),
    knock: () => <Clear solid w={1.5} d={SPARKLE_BR} />,
    badge: () => <path className="wd-s-ai" style={{ strokeWidth: 1.5 }} d={SPARKLE_BR} />,
  },
  // Previous / next field: a field box with an arrow
  prevField: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="10.5" width="27" height="11" />
        <path className="wd-s-blue" d="M20.5 16h-11M13.5 12l-4 4 4 4" />
      </>
    ),
  },
  nextField: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="10.5" width="27" height="11" />
        <path className="wd-s-blue" d="M11.5 16h11M18.5 12l4 4-4 4" />
      </>
    ),
  },
  // Done: the form page with a green check over its lower right
  completeForm: {
    box: 32,
    body: () => (
      <>
        <Page />
        <rect style={GREY} x="10.5" y="11.5" width="11" height="3" />
      </>
    ),
    knock: () => <Clear d="M16 24.5l4 4 9.5-10" />,
    badge: () => <path className="wd-s-green" style={MARK} d="M16 24.5l4 4 9.5-10" />,
  },
  // ---- Form Design ----
  fieldText: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="9.5" width="27" height="13" />
        <path d="M6.5 13.5h7M10 13.5v6" />
        <path className="wd-s-blue" d="M18.5 12.5v7" />
      </>
    ),
  },
  fieldCheckbox: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper" x="5.5" y="5.5" width="21" height="21" rx="2" />
        <path className="wd-s-blue" style={MARK} d="M10.5 16l4 4 7.5-8" />
      </>
    ),
  },
  fieldRadio: {
    box: 32,
    body: () => (
      <>
        <circle className="wd-f-paper" cx="16" cy="16" r="11.5" />
        <circle className="wd-f-blue" style={{ stroke: 'none' }} cx="16" cy="16" r="5" />
      </>
    ),
  },
  fieldChoice: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="9.5" width="27" height="13" />
        <path d="M20.5 9.5v13" />
        <path style={GREY} d="M6 16h10" />
        <path className="wd-s-blue" d="M23 14.5l2 2 2-2" />
      </>
    ),
  },
  fieldSignature: {
    box: 32,
    body: () => (
      <>
        <rect
          className="wd-f-paper"
          style={{ strokeDasharray: '2 1.5' }}
          x="2.5"
          y="7.5"
          width="27"
          height="17"
        />
        <path
          className="wd-s-blue"
          d="M6.5 19.5c2-3 3.5-7 3.5-8.5s-1.5-1-1.5 1c0 3 2 6 4 6s2-2 3-2 1 2 2.5 2 2-1 3-1"
        />
        <path d="M6.5 21.5h19" style={GREY} />
      </>
    ),
  },
  // Keep tool selected: a field with a pin over its corner
  fieldKeep: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="12.5" width="21" height="11" />
        <path style={GREY} d="M6 18h10" />
      </>
    ),
    knock: () => (
      <Clear solid w={1} d="M24.5 2.5l5 5-2 1-3.5 3.5.5 3-1.5 1.5-6.5-6.5 1.5-1.5 3 .5 3.5-3.5z" />
    ),
    badge: () => (
      <>
        <path
          className="wd-f-paper wd-s-blue"
          d="M24.5 2.5l5 5-2 1-3.5 3.5.5 3-1.5 1.5-6.5-6.5 1.5-1.5 3 .5 3.5-3.5z"
        />
        <path className="wd-s-blue" d="M18.5 13.5l-4 4" />
      </>
    ),
  },
  // Detect fields: a scan frame round a field
  fieldDetect: {
    box: 32,
    body: () => (
      <>
        <path d="M3.5 10.5v-7h7M21.5 3.5h7v7M28.5 21.5v7h-7M10.5 28.5h-7v-7" />
        <rect className="wd-f-paper wd-s-blue" x="8.5" y="12.5" width="15" height="7" />
      </>
    ),
  },
  // Date field: a calendar leaf, one day marked in blue
  dateField: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper" x="4.5" y="6.5" width="23" height="21" rx="1.5" />
        <path d="M4.5 12.5h23M10.5 4.5v4M21.5 4.5v4" />
        <path style={GREY} d="M8.5 17h3M14.5 17h3M20.5 17h3M8.5 22.5h3M14.5 22.5h3" />
        <rect className="wd-s-blue" x="20.5" y="21" width="3" height="3" />
      </>
    ),
  },
  // Preview: an eye, a blue iris
  preview: {
    box: 32,
    body: () => (
      <>
        <path
          className="wd-f-paper"
          d="M2.5 16c3.5-6 8-9 13.5-9s10 3 13.5 9c-3.5 6-8 9-13.5 9s-10-3-13.5-9z"
        />
        <circle className="wd-s-blue" cx="16" cy="16" r="5" />
        <circle className="wd-f-blue-mark" style={{ stroke: 'none' }} cx="16" cy="16" r="2" />
      </>
    ),
  },
  // Fill Form ▸ check / cross: the mark itself, drawn as an outlined shape
  checkMark: {
    box: 32,
    body: () => (
      <path className="wd-f-paper" d="M3.5 17l2.5-2.5 6.5 6.5 13.5-13.5 2.5 2.5-16 16z" />
    ),
  },
  crossMark: {
    box: 32,
    body: () => (
      <path
        className="wd-f-paper"
        d="M16 13.5 25 4.5 27.5 7 18.5 16 27.5 25 25 27.5 16 18.5 7 27.5 4.5 25 13.5 16 4.5 7 7 4.5z"
      />
    ),
  },
  // ---- Home / View / Annotate (were Fluent at 32px, PF-8) ----
  // Search: a magnifier, the lens papered, a blue glint
  search: {
    box: 32,
    body: () => (
      <>
        <circle className="wd-f-paper" cx="13" cy="13" r="9.5" />
        <path className="wd-s-blue" d="M8.5 12a5 5 0 0 1 4-4" />
        <rect
          className="wd-f-paper"
          x="-1.75"
          y="0"
          width="3.5"
          height="11"
          rx="1.75"
          transform="translate(20 20) rotate(-45)"
        />
      </>
    ),
  },
  // Print: a printer, the sheet going in and the printed one coming out
  print: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper" x="9.5" y="3.5" width="13" height="8" />
        <rect className="wd-f-paper" x="3.5" y="11.5" width="25" height="12" rx="1.5" />
        <path className="wd-s-blue" d="M23.5 15.5h2" />
        <rect className="wd-f-paper" x="8.5" y="18.5" width="15" height="10" />
        <path style={GREY} d="M11.5 22.5h9M11.5 25.5h6" />
      </>
    ),
  },
  // Document properties: the page holding label / value rows
  documentProperties: {
    box: 32,
    body: () => (
      <>
        <Page />
        <path className="wd-s-blue" d="M10.5 13.5h2M10.5 18.5h2M10.5 23.5h2" />
        <path style={GREY} d="M15.5 13.5h6M15.5 18.5h6M15.5 23.5h4" />
      </>
    ),
  },
  // Attachments: a paper clip
  attachments: {
    box: 32,
    body: () => (
      <path
        transform="rotate(35 16 16)"
        d="M21.5 9.5V24a5.5 5.5 0 0 1-11 0V6a3.75 3.75 0 0 1 7.5 0v16.5a1.75 1.75 0 0 1-3.5 0V9.5"
      />
    ),
  },
  // Hand tool: an open hand
  handTool: {
    box: 32,
    body: () => (
      <>
        <path
          className="wd-f-paper"
          d="M10.5 19.5V8a1.5 1.5 0 0 1 3 0V5.5a1.5 1.5 0 0 1 3 0V7a1.5 1.5 0 0 1 3 0v3a1.5 1.5 0 0 1 3 0v9.5c0 5-3 9-8 9h-1c-3 0-4.5-1.5-6.5-4l-4-5.5a1.6 1.6 0 0 1 2.4-2.1z"
        />
        <path d="M13.5 8v7M16.5 7v7.5M19.5 10v5" />
      </>
    ),
  },
  // Recognize text: a scan frame round a "T", a blue scan line across it
  recognizeText: {
    box: 32,
    body: () => (
      <>
        <path d="M3.5 9.5v-6h6M22.5 3.5h6v6M28.5 22.5v6h-6M9.5 28.5h-6v-6" />
        <path d="M10.5 9.5h11M16 9.5v13" />
        <path className="wd-s-blue" d="M6.5 16h19" />
      </>
    ),
  },
  // Measure: a ruler laid on the diagonal
  measure: {
    box: 32,
    body: () => (
      <g transform="rotate(-45 16 16)">
        <rect className="wd-f-paper" x="1.5" y="11.5" width="29" height="9" />
        <path d="M5.5 11.5v3M9.5 11.5v5M13.5 11.5v3M17.5 11.5v5M21.5 11.5v3M25.5 11.5v5" />
      </g>
    ),
  },
  // Sign: a signature on its line, a blue pen over the upper right
  sign: {
    box: 32,
    body: () => (
      <>
        <path d="M4 20.5c2.5-4 4-9 4-11s-2-1.5-2 1c0 4 2.5 8 5 8s2.5-3 4-3 1.5 3 3 3" />
        <path d="M3.5 25.5h21" />
      </>
    ),
    knock: () => <Clear solid w={1} d={PEN_TR} />,
    badge: () => (
      <>
        <path className="wd-f-paper wd-s-blue" d={PEN_TR} />
        <path className="wd-s-blue" d="M25 6l3 3" />
      </>
    ),
  },
  // Certificate signing: a certificate, a blue seal and ribbon on its corner
  certificate: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="5.5" width="27" height="17" />
        <path style={GREY} d="M6.5 10.5h13M6.5 14.5h9" />
      </>
    ),
    knock: () => (
      <>
        <circle cx="23" cy="19" r="6" />
        <rect x="18.5" y="21" width="9" height="10" />
      </>
    ),
    badge: () => (
      <g className="wd-s-blue">
        <path className="wd-f-paper" d="M20.5 22.5v6.5l2.5-1.5 2.5 1.5v-6.5" />
        <circle className="wd-f-paper" cx="23" cy="19" r="4" />
      </g>
    ),
  },
  // Signature panel: a window whose right pane lists checked signatures
  signaturePanel: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="4.5" width="27" height="23" />
        <path d="M17.5 4.5v23" />
        <path style={GREY} d="M6 9.5h8M6 13.5h8M6 17.5h5M20 15.5h7M20 24.5h7" />
        <path className="wd-s-blue" d="M20 10.5l1.5 1.5 3-3M20 19.5l1.5 1.5 3-3" />
      </>
    ),
  },
  // Line width: weights growing downwards, each an outlined bar
  lineWidth: {
    box: 32,
    body: () => (
      <>
        <path d="M3.5 6.5h25" />
        <rect className="wd-f-paper" x="3.5" y="11.5" width="25" height="3" />
        <rect className="wd-f-blue-soft wd-s-blue" x="3.5" y="19.5" width="25" height="7" />
      </>
    ),
  },
} satisfies Record<string, Glyph>

export type PdfGlyphName = keyof typeof PDF_GLYPHS

/** one hand-drawn PDF ribbon glyph (32px on big buttons) */
export function PdfGlyph({ name, accent }: { name: PdfGlyphName; accent?: string }) {
  return <WordGlyph glyph={PDF_GLYPHS[name]} accent={accent} />
}

/**
 * A glyph PDF shares with Docs (and the other editors): Docs' own drawing from
 * @genoffice/ui/shared-glyphs under Docs' key name, so the same command is the
 * same glyph on both ribbons. On a big button a 16-unit drawing (Highlight,
 * Underline, Page Width...) fills the 32px plate on the same 1px line (the
 * stylesheet draws it at 32 with stroke-width 0.5, the rule Docs applies the
 * other way round to its wide stacks); in a menu it stays 16px.
 */
export function DocsGlyph({ name, accent }: { name: SharedGlyphName; accent?: string }) {
  return <WordGlyph glyph={SHARED_GLYPHS[name]} accent={accent} />
}
