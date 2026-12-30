import { MENU_GLYPHS, OFFICE_GLYPHS } from '@genoffice/ui/office-glyphs'
import { WordGlyph, type Glyph } from '@genoffice/ui/word-glyph'
import { CONTEXTUAL_GLYPHS } from './word-icons-contextual'
import { DESIGN_GLYPHS } from './word-icons-design'
import { LAYOUT_GLYPHS } from './word-icons-layout'
import { PANE_GLYPHS } from './word-icons-pane'
import { PICTURE_GLYPHS } from './word-icons-picture'
import { REFERENCES_GLYPHS } from './word-icons-references'
import { MAILINGS_GLYPHS } from './word-icons-mailings'
import { REVIEW_VIEW_DRAW_GLYPHS } from './word-icons-review'
import { TABLE_GLYPHS } from './word-icons-table'

/**
 * Docs' own Home-tab glyphs for what carries colour or a shape the Fluent
 * set does not have (Paste, Format Painter, Clear Formatting, Text Effects,
 * Highlight, Font Color, the East Asian character tools, Shading, Borders,
 * Styles Pane). Original line art on one grid: 16 units drawn at 16px, 32 units
 * at 32px, one 1px line. The colours are chrome tokens (--wd-ico-*), defined
 * for light and dark in @genoffice/ui/tokens.css; the format and its drawing
 * (badge + knock) are @genoffice/ui/word-glyph. `accent` is the colour bar of the colour
 * buttons: a document colour the user picked, so it is painted as given.
 */
// the other tabs keep their glyphs in word-icons-<tab>.tsx
const GLYPHS = {
  ...DESIGN_GLYPHS,
  ...LAYOUT_GLYPHS,
  ...PICTURE_GLYPHS,
  ...PANE_GLYPHS,
  ...MENU_GLYPHS,
  ...TABLE_GLYPHS,
  ...CONTEXTUAL_GLYPHS,
  // drawn for the other editors first, the same command here
  crop: OFFICE_GLYPHS.crop,
  dateTime32: OFFICE_GLYPHS.dateTime32,
  delete32: OFFICE_GLYPHS.delete32,
  ...REFERENCES_GLYPHS,
  ...MAILINGS_GLYPHS,
  ...REVIEW_VIEW_DRAW_GLYPHS,
  // Convert: the dog-eared page with two blue arrows chasing each other round
  // its lower-right corner; the page stops short of them
  convert: {
    box: 32,
    body: () => (
      <>
        <path className="wd-f-paper" d="M4.5 2.5h13l6 6v21h-19z" />
        <path d="M17.5 2.5v6h6" />
        <path d="M8.5 12.5h11M8.5 15.5h11M8.5 18.5h11M8.5 21.5h7" />
      </>
    ),
    knock: () => <circle cx="23" cy="22.5" r="8" />,
    badge: () => (
      <path
        className="wd-s-blue"
        d="M18.2 20.7a5.2 5.2 0 0 1 9.8.3M28 17.5V21h-3.5M27.8 24.3a5.2 5.2 0 0 1-9.8-.3M18 27.5V24h3.5"
      />
    ),
  },
  paste: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-tan" x="4.5" y="5.5" width="17" height="22" rx="2" />
        <rect className="wd-f-metal" x="9.5" y="3.5" width="7" height="4.5" rx="1" />
      </>
    ),
    // the sheet lies over the clipboard and hides it
    knock: () => <path d="M13.5 12.5h10l4 4v12.5h-14z" />,
    badge: () => (
      <>
        <path className="wd-f-paper" d="M13.5 12.5h10l4 4v12.5h-14z" />
        <path d="M23.5 12.5v4h4M16.5 19.5h8M16.5 22.5h8M16.5 25.5h5" />
      </>
    ),
  },
  formatPainter: {
    box: 16,
    body: () => (
      <>
        {/* the same tan as Paste's clipboard beside it */}
        <rect className="wd-f-tan" x="3.5" y="1.5" width="9" height="5" rx="0.5" />
        <path d="M3.5 6.5h9v2a1 1 0 0 1-1 1h-7a1 1 0 0 1-1-1zM6.8 9.5v3.8a1.2 1.2 0 0 0 2.4 0V9.5" />
      </>
    ),
  },
  clearFormat: {
    box: 16,
    // a capital A with a purple eraser lying over its right foot, as in Word;
    // the eraser's rubber end (lower left) is tinted
    body: () => <path d="M2 13.5 6.5 1.5l4.5 12M3.6 9.5h5" />,
    // the eraser lies over the A's right leg and hides it, with a gap
    knock: () => <path style={{ strokeWidth: 3 }} d="M7.5 12.5 12 8l2.5 2.5L10 15z" />,
    badge: () => (
      <>
        <path className="wd-f-paper wd-s-purple" d="M7.5 12.5 12 8l2.5 2.5L10 15z" />
        <path className="wd-f-purple-soft wd-s-purple" d="M7.5 12.5 9 11l2.5 2.5L10 15z" />
      </>
    ),
  },
  phoneticGuide: {
    box: 16,
    // the guide over its text, as in Word: small "abc" along the top left
    // and a blue slanted A at the lower right
    body: () => (
      <>
        <g style={{ strokeWidth: 0.75 }}>
          <circle cx="2.75" cy="4.75" r="1.5" />
          <path d="M4.25 3v3.25M6 1v5.25" />
          <circle cx="7.5" cy="4.75" r="1.5" />
          <path d="M12.3 3.6A1.5 1.5 0 1 0 12.3 5.9" />
        </g>
        <path className="wd-s-sky" d="M6.5 14.5 12.5 8l1 6.5M8.4 12.5h4.8" />
      </>
    ),
  },
  charBorder: {
    box: 16,
    // a capital A inside a square frame
    body: () => (
      <>
        <rect className="wd-f-paper" x="1.5" y="1.5" width="13" height="13" />
        <path d="M4.5 12 8 4l3.5 8M5.6 9.5h4.8" />
      </>
    ),
  },
  strike: {
    box: 16,
    // a lowercase "ab" with a strike line running across both letters
    body: () => (
      <>
        <ellipse cx="4.25" cy="10.25" rx="2.25" ry="2.75" />
        <path d="M6.5 7.5v6M9 3v10.5" />
        <ellipse cx="11.25" cy="10.25" rx="2.25" ry="2.75" />
        <path d="M1.5 9.5h13" />
      </>
    ),
  },
  textEffects: {
    box: 16,
    body: () => (
      <path
        className="wd-f-blue-soft wd-s-blue"
        fillRule="evenodd"
        d="M6.6 1.5h2.8l4.6 12.5h-2.9l-1-2.8H5.9l-1 2.8H2zm1.4 4L6.7 8.9h2.6z"
      />
    ),
  },
  highlight: {
    box: 16,
    body: (accent) => (
      <>
        {/* the pen spans the same 1.5–11.5 band as Font Color's A beside it,
            so the two read at one size over their matching colour bars */}
        <path className="wd-f-paper" d="m5 8 6.5-6.5 3 3L8 11z" />
        <path d="m5 8-1.5 3.5L8 11M9.8 3.2l3 3" />
        <rect x="1" y="13" width="14" height="3" style={{ fill: accent, stroke: 'none' }} />
      </>
    ),
  },
  fontColor: {
    box: 16,
    body: (accent) => (
      <>
        <path d="M4 11.5 8 1.5l4 10M5.5 8h5" />
        <rect x="1" y="13" width="14" height="3" style={{ fill: accent, stroke: 'none' }} />
      </>
    ),
  },
  charShading: {
    box: 16,
    // a capital A on a grey shaded square
    body: () => (
      <>
        <rect
          className="wd-f-shade"
          x="1"
          y="1"
          width="14"
          height="14"
          style={{ stroke: 'none' }}
        />
        <path d="M4.5 12 8 4l3.5 8M5.6 9.5h4.8" />
      </>
    ),
  },
  encloseChars: {
    box: 16,
    // a CJK-style character inside a circle: a dot, a roof, a hooked stroke
    // with a cross stroke, and a stem that turns left at its foot
    body: () => (
      <>
        <circle className="wd-f-paper" cx="8" cy="8" r="6.5" />
        <path d="M8 3.5v1M5 6.5v-1.5h6v1.5M6 7h4L8 8.5v3.25a.75.75 0 0 1-.75.75H6.5M4.5 10h7" />
      </>
    ),
  },
  asianLayout: {
    box: 16,
    body: () => (
      <>
        <path d="M4.5 15 8 7l3.5 8M5.8 12.3h4.4" />
        <path d="M2 3.5h12M4 1.6 2 3.5l2 1.9M12 1.6l2 1.9-2 1.9" />
      </>
    ),
  },
  showMarks: {
    box: 16,
    // Word for Mac: a tab arrow (→) at the lower left, a return mark (↵) at the upper right
    body: () => (
      <>
        <path d="M1.5 10.5h5.5M5.2 8.7 7 10.5l-1.8 1.8" />
        <path d="M14.5 2v5H8.5M10.3 5.2 8.5 7l1.8 1.8" />
      </>
    ),
  },
  // Shading: a paint bucket tipped onto its corner, its mouth to the upper
  // right, a handle looping up out of it and a blue drop falling from its
  // lip, over the colour bar
  shading: {
    box: 16,
    body: (accent) => (
      <>
        <path d="M4.5 5.5V3a2 2 0 0 1 4 0v2.5" />
        <path className="wd-f-paper" d="M6 3 10.5 7.5 6.5 11.5 2 7z" />
        <path className="wd-f-blue wd-s-blue" d="M10.5 7c1.5.5 3 1.75 3 3a1.25 1.25 0 0 1-2.5 0z" />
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
  borders: {
    box: 16,
    body: () => (
      <>
        <path
          style={{ strokeDasharray: '1 1.5' }}
          d="M2.5 1.5v11M13.5 1.5v11M2.5 1.5h11M8 2.5v10M3.5 7.5h9.5"
        />
        <path d="M1.5 14.5h13" />
      </>
    ),
  },
  styles: {
    box: 32,
    body: () => (
      <>
        <path d="M4 22.5 10 6.5l6 16M6.4 17h7.2" />
        <path className="wd-f-blue wd-s-blue" d="m15.5 27.5 1-4 9-9 3 3-9 9z" />
      </>
    ),
  },
  // Styles Pane: a blank canvas with a paintbrush laid across its lower-right
  // corner, a light-blue tip, as in Word; the frame stops short of the brush
  stylesPane: {
    box: 32,
    body: () => <rect className="wd-f-paper" x="2.5" y="2.5" width="23" height="23" />,
    // the brush lies over the canvas corner and hides it, with a gap
    knock: () => (
      <g style={{ strokeWidth: 3 }}>
        <path d="M18.9 22.9 27.4 14.4a1.5 1.5 0 0 1 2.1 2.1L21 25z" />
        <path d="M18.9 22.9 21 25c0 2.5-3 4.5-7.5 4.5 0-4 2-6.6 5.4-6.6z" />
      </g>
    ),
    badge: () => (
      <>
        <path className="wd-f-paper" d="M18.9 22.9 27.4 14.4a1.5 1.5 0 0 1 2.1 2.1L21 25z" />
        <path
          className="wd-f-blue-light wd-s-blue"
          d="M18.9 22.9 21 25c0 2.5-3 4.5-7.5 4.5 0-4 2-6.6 5.4-6.6z"
        />
      </>
    ),
  },
  // ---- Font group letterforms: Word's light grey letters ----
  growFont: {
    box: 16,
    body: () => <path d="M1.5 14 6 2.5 10.5 14M3.2 9.8h5.6M11.6 4.6l1.7-2 1.7 2" />,
  },
  shrinkFont: {
    box: 16,
    body: () => <path d="M1.5 14 6 2.5 10.5 14M3.2 9.8h5.6M11.6 2.6l1.7 2 1.7-2" />,
  },
  changeCase: {
    box: 16,
    body: () => (
      <>
        <path d="M1 13.5 4.8 3.5l3.8 10M2.4 10h4.8" />
        <ellipse cx="12" cy="11.2" rx="2" ry="2.3" />
        <path d="M14 8.6v4.9" />
      </>
    ),
  },
  bold: {
    box: 16,
    body: () => (
      <path
        style={{ strokeWidth: 1.7 }}
        d="M4.6 2.6h3.9a2.45 2.45 0 0 1 0 4.9H4.6zM4.6 7.5h4.5a2.95 2.95 0 0 1 0 5.9H4.6z"
      />
    ),
  },
  italic: {
    box: 16,
    body: () => <path d="M7.5 2.5h5M3.5 13.5h5M10 2.5 6 13.5" />,
  },
  underline: {
    box: 16,
    body: () => <path d="M4.5 2.5v5.2a3.5 3.5 0 0 0 7 0V2.5M3.5 14.5h9" />,
  },
  subscript: {
    box: 16,
    body: () => (
      <>
        <path d="M2 4.5 8 11.5M8 4.5 2 11.5" />
        <path
          className="wd-s-blue"
          style={{ strokeWidth: 0.85 }}
          d="M10.4 10.6a1.05 1.05 0 0 1 2.1.2c0 1-2.1 1.6-2.1 3h2.4"
        />
      </>
    ),
  },
  superscript: {
    box: 16,
    body: () => (
      <>
        <path d="M2 5.5 8 12.5M8 5.5 2 12.5" />
        <path
          className="wd-s-blue"
          style={{ strokeWidth: 0.85 }}
          d="M10.4 2.6a1.05 1.05 0 0 1 2.1.2c0 1-2.1 1.6-2.1 3h2.4"
        />
      </>
    ),
  },

  // ---- Paragraph group: thin grey lines with Word's blue markers ----
  bullets: {
    box: 16,
    body: () => (
      <>
        <g className="wd-f-blue-mark" style={{ stroke: 'none' }}>
          <rect x="1.2" y="2.2" width="1.7" height="1.7" />
          <rect x="1.2" y="7.2" width="1.7" height="1.7" />
          <rect x="1.2" y="12.2" width="1.7" height="1.7" />
        </g>
        <path d="M5.5 3h9M5.5 8h9M5.5 13h9" />
      </>
    ),
  },
  numbering: {
    box: 16,
    body: () => (
      <>
        <g className="wd-s-blue" style={{ strokeWidth: 0.7 }}>
          <path d="M1.7 1.9l.8-.6v3.4" />
          <path d="M1.4 6.9a.9.9 0 0 1 1.8.1c0 .8-1.8 1.3-1.8 2.3h1.9" />
          <path d="M1.4 11.3h1.7l-.9 1.2a.85.85 0 1 1-.8 1.4" />
        </g>
        <path d="M5.5 3h9M5.5 8h9M5.5 13h9" />
      </>
    ),
  },
  multilevel: {
    box: 16,
    body: () => (
      <>
        <g className="wd-s-blue" style={{ strokeWidth: 0.7 }}>
          <path d="M1.7 1.9l.8-.6v3.4" />
          <path d="M5.6 7.6a.9.9 0 1 0 0 1.2M5.9 7.1v2.2" />
          <path d="M8.6 12v2.3M8.6 10.9v.1" />
        </g>
        <path d="M4.5 3h10M7.5 8h7M10.5 13h4" />
      </>
    ),
  },
  indentDec: {
    box: 16,
    body: () => (
      <>
        <path d="M1.5 2.5h13M7.5 6.2h7M7.5 9.8h7M1.5 13.5h13" />
        <path className="wd-s-blue" d="M5.5 8h-4M3.3 6.2 1.5 8l1.8 1.8" />
      </>
    ),
  },
  indentInc: {
    box: 16,
    body: () => (
      <>
        <path d="M1.5 2.5h13M7.5 6.2h7M7.5 9.8h7M1.5 13.5h13" />
        <path className="wd-s-blue" d="M1.5 8h4M3.7 6.2 5.5 8 3.7 9.8" />
      </>
    ),
  },
  sort: {
    box: 16,
    body: () => (
      <>
        <path className="wd-s-blue" d="M1.8 7 3.7 1.6 5.6 7M2.4 5.3h2.6" />
        <path d="M1.9 9.4h3.6L1.9 14.4h3.6M11 1.5v13M8.8 12.3 11 14.5l2.2-2.2" />
      </>
    ),
  },
  alignLeft: {
    box: 16,
    body: () => <path d="M1.5 2.5h13M1.5 6.2h9M1.5 9.8h13M1.5 13.5h9" />,
  },
  alignCenter: {
    box: 16,
    body: () => <path d="M1.5 2.5h13M3.5 6.2h9M1.5 9.8h13M3.5 13.5h9" />,
  },
  alignRight: {
    box: 16,
    body: () => <path d="M1.5 2.5h13M5.5 6.2h9M1.5 9.8h13M5.5 13.5h9" />,
  },
  alignJustify: {
    box: 16,
    body: () => <path d="M1.5 2.5h13M1.5 6.2h13M1.5 9.8h13M1.5 13.5h13" />,
  },
  alignDistributed: {
    box: 16,
    body: () => (
      <>
        <path d="M1.5 1.5v13M14.5 1.5v13M3.5 7.5h9M3.5 10.5h9M3.5 13.5h9" />
        <path className="wd-s-blue" d="M3.5 3.5h9M5 2 3.5 3.5 5 5M11 2l1.5 1.5L11 5" />
      </>
    ),
  },
  lineSpacing: {
    box: 16,
    body: () => (
      <>
        <path className="wd-s-blue" d="M3 1.5v13M1.3 3.2 3 1.5l1.7 1.7M1.3 12.8 3 14.5l1.7-1.7" />
        <path d="M6.5 3.5h8M6.5 6.5h8M6.5 9.5h8M6.5 12.5h8" />
      </>
    ),
  },

  // ---- Insert tab: Docs' own 32px glyphs (pages, illustrations, links,
  // comments, header & footer, text, symbols). One dog-eared page shape is
  // shared by every page-based glyph so they line up across the tab. ----
  coverPage: {
    box: 32,
    body: () => (
      <>
        <path className="wd-f-paper" d="M6.5 2.5h13l6 6v21h-19z" />
        <path d="M19.5 2.5v6h6" />
        <path d="M10.5 12.5h11M10.5 15.5h11M10.5 18.5h11M10.5 21.5h7" />
      </>
    ),
  },
  blankPage: {
    box: 32,
    body: () => (
      <>
        <path className="wd-f-paper" d="M6.5 2.5h13l6 6v21h-19z" />
        <path d="M19.5 2.5v6h6" />
      </>
    ),
  },
  pageBreak: {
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
  table: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper" x="3.5" y="4.5" width="25" height="23" />
        <rect
          className="wd-f-shade"
          x="3.5"
          y="4.5"
          width="25"
          height="5"
          style={{ stroke: 'none' }}
        />
        <path d="M3.5 4.5h25v23h-25zM3.5 9.5h25M3.5 15.5h25M3.5 21.5h25M11.5 4.5v23M20.5 4.5v23" />
      </>
    ),
  },
  picture: {
    box: 32,
    body: () => (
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
    ),
  },
  shapes: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-blue wd-s-blue" x="3.5" y="3.5" width="15" height="15" />
      </>
    ),
    // the circle lies over the square's corner and hides it
    knock: () => <circle cx="19.5" cy="19.5" r="9" />,
    badge: () => <circle className="wd-f-paper" cx="19.5" cy="19.5" r="9" />,
  },
  iconSet: {
    box: 32,
    // Word's Icons: a round blue bird (head up, beak to the right, body and
    // tail sweeping down-left) with a white leaf laid over its lower right
    body: () => (
      <>
        <path
          className="wd-f-blue wd-s-blue"
          d="M2.5 20.5c3.5-.5 5.5-2.5 6.5-6 1-4.5 4-8.5 8.5-8.5a4.6 4.6 0 0 1 4.3 2.9l3.2 1.1-3.1 1.6c-.3 6.4-5 10.4-11.4 10.4-3.3 0-6.2-.5-8-1.5z"
        />
      </>
    ),
    // the eye is a hole in the bird; the leaf lies over the bird and hides it
    knock: () => (
      <>
        <circle cx="18.3" cy="9" r="1" />
        <path d="M11.5 29.5c.4-7.6 5.8-13.3 17-14-.6 8.6-6.4 13.9-17 14z" />
      </>
    ),
    badge: () => (
      <>
        <path className="wd-f-paper" d="M11.5 29.5c.4-7.6 5.8-13.3 17-14-.6 8.6-6.4 13.9-17 14z" />
        <path d="M11.5 29.5c3.5-4.5 7.5-8 12-10.5" />
      </>
    ),
  },
  chart: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-shade" x="4.5" y="15.5" width="6" height="12" />
        <rect className="wd-f-blue wd-s-blue" x="13" y="5.5" width="6" height="22" />
        <rect className="wd-f-blue-light" x="21.5" y="10.5" width="6" height="17" />
        <path d="M2.5 27.5h27" />
      </>
    ),
  },
  link: {
    box: 32,
    body: () => (
      <>
        <rect x="2.5" y="9.5" width="17" height="9" rx="4.5" />
        <rect x="12.5" y="13.5" width="17" height="9" rx="4.5" />
      </>
    ),
  },
  // Bookmark: our dog-eared page with a light-blue ribbon, notched at its
  // foot, hanging over the page's lower right; the page stops short of it
  bookmark: {
    box: 32,
    body: () => (
      <>
        <path className="wd-f-paper" d="M4.5 2.5h13l6 6v21h-19z" />
        <path d="M17.5 2.5v6h6" />
      </>
    ),
    knock: () => <path style={{ strokeWidth: 3 }} d="M20.5 13.5h8v16l-4-3-4 3z" />,
    badge: () => <path className="wd-f-blue-light wd-s-blue" d="M20.5 13.5h8v16l-4-3-4 3z" />,
  },
  crossRef: {
    box: 32,
    body: () => (
      <>
        <path className="wd-f-paper" d="M3.5 3.5h13v20h-13z" />
      </>
    ),
    // the second page lies over the first and hides its corner
    knock: () => <path d="M13.5 8.5h15v21h-15z" />,
    badge: () => (
      <>
        <path className="wd-f-paper" d="M13.5 8.5h15v21h-15z" />
        <path className="wd-s-red" d="M6.5 9.5h4M18.5 15.5h6" />
        <path d="M6.5 13.5h7M6.5 17.5h7M17.5 19.5h8M17.5 23.5h8" />
      </>
    ),
  },
  // New Comment: a wide speech bubble with its tail at the lower left and a
  // bold green plus on its top-left corner, as in Word; the bubble stops
  // short of the plus
  comment: {
    box: 32,
    body: () => (
      <path
        className="wd-f-paper"
        d="M5.5 6.5h22a1 1 0 0 1 1 1v14a1 1 0 0 1-1 1h-13l-6 5v-5h-3a1 1 0 0 1-1-1v-14a1 1 0 0 1 1-1z"
      />
    ),
    knock: () => <path style={{ strokeWidth: 5 }} d="M6 3v7M2.5 6.5h7" />,
    badge: () => <path className="wd-s-green" style={{ strokeWidth: 2 }} d="M6 3v7M2.5 6.5h7" />,
  },
  header: {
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
      </>
    ),
  },
  footer: {
    box: 32,
    body: () => (
      <>
        <path className="wd-f-paper" d="M6.5 2.5h13l6 6v21h-19z" />
        <path d="M19.5 2.5v6h6" />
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
  pageNumber: {
    box: 32,
    body: () => (
      <>
        <path className="wd-f-paper" d="M6.5 2.5h13l6 6v21h-19z" />
        <path d="M19.5 2.5v6h6" />
        <path className="wd-s-blue" d="M14.5 14.5l-1.5 9M18.5 14.5l-1.5 9M11.5 17h9M11 21h9" />
      </>
    ),
  },
  textBox: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper wd-s-blue" x="4.5" y="4.5" width="23" height="23" />
        <path className="wd-s-blue" d="M11 23 16 9l5 14M12.8 18.5h6.4" />
      </>
    ),
    // the handles lie over the frame's corners and hide them
    knock: () => (
      <>
        <rect x="3" y="3" width="3" height="3" />
        <rect x="26" y="3" width="3" height="3" />
        <rect x="3" y="26" width="3" height="3" />
        <rect x="26" y="26" width="3" height="3" />
      </>
    ),
    badge: () => (
      <>
        <g className="wd-f-paper">
          <rect x="3" y="3" width="3" height="3" />
          <rect x="26" y="3" width="3" height="3" />
          <rect x="3" y="26" width="3" height="3" />
          <rect x="26" y="26" width="3" height="3" />
        </g>
      </>
    ),
  },
  // WordArt: a pen-drawn A in WordArt blue, as in Word: a long bowed sweep
  // up to the right, a drop from its peak, and a crossbar falling right
  wordArt: {
    box: 32,
    body: () => (
      <path
        className="wd-s-wordart"
        style={{ strokeWidth: 2.5 }}
        d="M4.5 21.5C11 17 18 10 26 3.5M26 3.5c-1 8.5-1.75 16.5-2.5 25M12.5 14.5c4 .75 8 2.5 11.5 5"
      />
    ),
  },
  dropCap: {
    box: 32,
    body: () => (
      <>
        <path
          className="wd-s-blue"
          style={{ strokeWidth: 1.3 }}
          d="M2.5 20.5 8.5 4l6 16.5M4.6 15h7.8"
        />
        <path d="M18.5 5.5h11M18.5 10.5h11M18.5 15.5h11M18.5 20.5h11M2.5 26.5h27" />
      </>
    ),
  },
  field: {
    box: 16,
    body: () => (
      <>
        <rect className="wd-f-paper" x="1.5" y="4.5" width="13" height="7" />
        <rect
          className="wd-f-shade"
          x="3.5"
          y="6.5"
          width="9"
          height="3"
          style={{ stroke: 'none' }}
        />
      </>
    ),
  },
  dateTime: {
    box: 16,
    body: () => (
      <>
        <path className="wd-f-paper" d="M1.5 2.5h11v11h-11z" />
        <path d="M1.5 5.5h11M4.5 1v3M9.5 1v3" />
      </>
    ),
    // the clock lies over the calendar's corner and hides it
    knock: () => <circle cx="11.5" cy="11.5" r="3.5" />,
    badge: () => (
      <>
        <circle className="wd-f-paper wd-s-blue" cx="11.5" cy="11.5" r="3.5" />
        <path className="wd-s-blue" style={{ strokeWidth: 0.8 }} d="M11.5 9.8v1.9l1.2.8" />
      </>
    ),
  },
  object: {
    box: 16,
    body: () => (
      <>
        <rect className="wd-f-paper" x="1.5" y="1.5" width="10" height="9" />
      </>
    ),
    // the front window lies over the back one and hides its corner
    knock: () => <rect x="4.5" y="5.5" width="10" height="9" />,
    badge: () => (
      <>
        <rect className="wd-f-paper" x="4.5" y="5.5" width="10" height="9" />
        <rect
          className="wd-f-blue"
          x="4.5"
          y="5.5"
          width="10"
          height="2"
          style={{ stroke: 'none' }}
        />
      </>
    ),
  },
  // ---- Insert ▸ Chart menu: Word's 16px category glyphs ----
  chartColumn: {
    box: 16,
    body: () => (
      <>
        <rect className="wd-f-shade" x="2.5" y="8.5" width="3" height="5" />
        <rect className="wd-f-blue wd-s-blue" x="6.5" y="2.5" width="3" height="11" />
        <rect className="wd-f-paper" x="10.5" y="5.5" width="3" height="8" />
        <path d="M1 13.5h14" />
      </>
    ),
  },
  chartLine: {
    box: 16,
    body: () => (
      <>
        <path className="wd-s-blue" d="m1.5 12.5 4-5 3 3 6-7" />
        <path d="m1.5 6.5 4 2 3-4 6 4" style={{ strokeDasharray: '1.5 1' }} />
      </>
    ),
  },
  chartPie: {
    box: 16,
    body: () => (
      <>
        <circle className="wd-f-paper" cx="8" cy="8" r="6.5" />
        <path className="wd-f-blue wd-s-blue" d="M8 8V1.5A6.5 6.5 0 0 1 14.5 8z" />
      </>
    ),
  },
  chartHierarchy: {
    box: 16,
    body: () => (
      <>
        <rect className="wd-f-blue wd-s-blue" x="1.5" y="1.5" width="7" height="13" />
        <rect className="wd-f-shade" x="8.5" y="1.5" width="6" height="7" />
        <rect className="wd-f-paper" x="8.5" y="8.5" width="6" height="6" />
      </>
    ),
  },
  chartStat: {
    box: 16,
    body: () => (
      <>
        <g className="wd-f-blue wd-s-blue">
          <rect x="1.5" y="9.5" width="3" height="4" />
          <rect x="4.5" y="4.5" width="3" height="9" />
          <rect x="7.5" y="2.5" width="3" height="11" />
          <rect x="10.5" y="7.5" width="3" height="6" />
        </g>
        <path d="M1 13.5h14" />
      </>
    ),
  },
  chartScatter: {
    box: 16,
    body: () => (
      <>
        <path d="M1.5 1.5v13h13" />
        <g className="wd-f-blue-mark" style={{ stroke: 'none' }}>
          <rect x="4" y="9" width="2" height="2" />
          <rect x="7" y="6" width="2" height="2" />
          <rect x="10" y="7.5" width="2" height="2" />
          <rect x="12" y="3" width="2" height="2" />
          <rect x="5.5" y="3.5" width="2" height="2" />
        </g>
      </>
    ),
  },
  chartWaterfall: {
    box: 16,
    body: () => (
      <>
        <rect className="wd-f-shade" x="1.5" y="3.5" width="3" height="10" />
        <rect className="wd-f-blue wd-s-blue" x="4.5" y="3.5" width="3" height="4" />
        <rect className="wd-f-blue wd-s-blue" x="7.5" y="7.5" width="3" height="3" />
        <rect className="wd-f-shade" x="10.5" y="10.5" width="3" height="3" />
        <path d="M1 13.5h14" />
      </>
    ),
  },
  equation: {
    box: 32,
    body: () => (
      <path d="M4 11.5c1-2 2.5-3 4.5-3h19M11.5 8.5v20M20.5 8.5v16.5c0 2.5 1.5 3.5 4.5 3" />
    ),
  },
  symbol: {
    box: 32,
    body: () => (
      <path d="M4.5 27.5h7.5v-3c-4-2-6.5-5.7-6.5-10.2a10.5 10.5 0 0 1 21 0c0 4.5-2.5 8.2-6.5 10.2v3h7.5" />
    ),
  },
  number: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="5.5" width="27" height="21" />
        <rect x="5.5" y="8.5" width="21" height="15" />
        <path className="wd-s-blue" d="M15 11l-1.5 10M19.5 11 18 21M12 14.2h10M11.5 17.8h10" />
      </>
    ),
  },
} satisfies Record<string, Glyph>

export type WordIconName = keyof typeof GLYPHS

/** one of Docs' own Home-tab glyphs; 16px small, 32px on big buttons */
export function WordIcon({
  name,
  accent,
  small,
  size,
}: {
  name: WordIconName
  accent?: string
  /** a letterform (ab): drawn at text size like Word's B / I / U, not enlarged */
  small?: boolean
  /** px to draw at instead of the glyph's box: a big button's glyph on a menu row */
  size?: number
}) {
  return <WordGlyph glyph={GLYPHS[name]} accent={accent} small={small} size={size} />
}
