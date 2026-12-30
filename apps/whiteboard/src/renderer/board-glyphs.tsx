import type { Glyph } from '@genoffice/ui/word-glyph'

/**
 * The board's own hand-drawn glyphs: commands that no Fluent icon and no
 * other app's drawing carries (connector routes, swimlanes,
 * templates, ungroup, to front / to back). Same rules as Docs' word-icons:
 * a 16- or 32-unit box, one 1px round-capped line in currentColor, paper
 * fills from `.wd-f-paper`, colours only from the `--wd-ico-*` classes, and
 * corner marks as a `badge` with a `knock` that clears the line round them.
 */

/** the clearance round a stroked mark: the same path, 2 units wider each side */
function Clear({ d, w = 1 }: { d: string; w?: number }) {
  return <path style={{ fill: 'none', strokeWidth: w + 4 }} d={d} />
}

/** the swimlane pool (16 grid): a title lane over two lanes */
const POOL = 'M1.5 2.5h13v8h-13zM1.5 5.5h13M1.5 8h13'

/** an open arrowhead at (x, y) pointing right */
const head = (x: number, y: number) => `M${x - 2.5} ${y - 2.5}l2.5 2.5-2.5 2.5`

/** a topic of a mind map (16 grid): a box 5 wide and 4 tall from its top left corner */
const topic = (x: number, y: number) => `M${x} ${y}h5v4h-5z`

export const BOARD_GLYPHS = {
  // a subtopic: the topic and, filled, the new one it leads to. The fill is what tells the new
  // topic from the old where the bars draw every glyph in one ink
  mindSubtopic: {
    box: 16,
    body: () => (
      <>
        <path d={`${topic(1.5, 6)}M6.5 8h3`} />
        <path className="wd-s-blue wd-f-blue-mark" d={topic(9.5, 6)} />
      </>
    ),
  },
  // a topic beside: the topic over, filled, the new one, both off one branch
  mindTopic: {
    box: 16,
    body: () => (
      <>
        <path d={`${topic(9.5, 2)}M1.5 8h4M9.5 4h-4v8h4`} />
        <path className="wd-s-blue wd-f-blue-mark" d={topic(9.5, 10)} />
      </>
    ),
  },
  // a parent topic: filled, the new topic the old one now hangs from
  mindParent: {
    box: 16,
    body: () => (
      <>
        <path d={`${topic(9.5, 6)}M6.5 8h3`} />
        <path className="wd-s-blue wd-f-blue-mark" d={topic(1.5, 6)} />
      </>
    ),
  },
  // a relationship: two topics apart and a dashed sweep from one to the other
  mindRelationship: {
    box: 16,
    body: () => (
      <>
        <path d={`${topic(1.5, 10.5)}${topic(9.5, 1.5)}`} />
        <path
          className="wd-s-blue"
          style={{ strokeDasharray: '2 1.5' }}
          d="M4 10.5c0-4 3-7 5.5-7"
        />
      </>
    ),
  },
  // the structures of a mind map: to both sides, to one side, level by level, as a list
  structMap: {
    box: 16,
    body: () => (
      <>
        <path d="M5.5 6h5v4h-5z" />
        <path
          className="wd-s-blue"
          d="M10.5 8H12M12 4.5v7M12 4.5h2.5M12 11.5h2.5M5.5 8H4M4 4.5v7M4 4.5H1.5M4 11.5H1.5"
        />
      </>
    ),
  },
  structRight: {
    box: 16,
    body: () => (
      <>
        <path d="M1.5 6h5v4h-5z" />
        <path className="wd-s-blue" d="M6.5 8H9M9 3.5v9M9 3.5h5.5M9 8h5.5M9 12.5h5.5" />
      </>
    ),
  },
  structLeft: {
    box: 16,
    body: () => (
      <>
        <path d="M9.5 6h5v4h-5z" />
        <path className="wd-s-blue" d="M9.5 8H7M7 3.5v9M7 3.5H1.5M7 8H1.5M7 12.5H1.5" />
      </>
    ),
  },
  structOrg: {
    box: 16,
    body: () => (
      <>
        <path d="M5.5 1.5h5v4h-5z" />
        <path className="wd-s-blue" d="M8 5.5v3M3 11V8.5h10V11M8 8.5V11" />
        <path d="M1.5 11h3v3h-3zM6.5 11h3v3h-3zM11.5 11h3v3h-3z" />
      </>
    ),
  },
  structTree: {
    box: 16,
    body: () => (
      <>
        <path d="M1.5 1.5h6v4h-6z" />
        <path className="wd-s-blue" d="M3.5 5.5v8H6M3.5 8.5H6" />
        <path d="M6 7h6v3H6zM6 12h6v3H6z" />
      </>
    ),
  },
  structTimeline: {
    box: 16,
    body: () => (
      <>
        <path d="M1.5 6h4v4h-4z" />
        <path className="wd-s-blue" d="M5.5 8h9M8.5 8V4.5H11M12 8v3.5h2.5" />
        <path d="M7.5 7h2v2h-2zM11 7h2v2h-2z" />
      </>
    ),
  },
  structFishbone: {
    box: 16,
    body: () => (
      <>
        <path d="M1.5 6h4v4h-4z" />
        <path className="wd-s-blue" d="M5.5 8h9M7 8l2.5-5M10 8l2.5 5" />
        <path d="M9.5 2h3M12.5 14h2" />
      </>
    ),
  },
  // a boundary: a dashed outline around two topics
  mindBoundary: {
    box: 16,
    body: () => (
      <>
        <path className="wd-s-blue" style={{ strokeDasharray: '2 1.5' }} d="M1.5 1.5h13v13h-13z" />
        <path d="M4.5 4.5h7v2.5h-7zM4.5 9h7v2.5h-7z" />
      </>
    ),
  },
  // markers and labels: a topic with a flag before its words and a label under it
  mindMarker: {
    box: 16,
    body: () => (
      <>
        <path d="M1.5 2.5h13v7h-13z" />
        <path className="wd-s-blue" d="M4.5 4v4M4.5 4.5h3v2h-3" />
        <path d="M9.5 6h3" />
        <path className="wd-s-blue" d="M1.5 12.5h6v2h-6z" />
      </>
    ),
  },
  // a summary: three topics gathered by a brace into one
  mindSummary: {
    box: 16,
    body: () => (
      <>
        <path d="M1.5 3.5h4M1.5 8h4M1.5 12.5h4" />
        <path
          className="wd-s-blue"
          d="M7.5 2.5c2.5 0 0 5.5 2.5 5.5c-2.5 0 0 5.5-2.5 5.5M10 8h1.5"
        />
        <path d="M11.5 6.5h3v3h-3z" />
      </>
    ),
  },
  // a straight connector: one line rising to the right, arrowhead at its end
  routeStraight: {
    box: 16,
    body: () => <path d="M2.5 13.5l11-11M8.5 2.5h5v5" />,
  },
  // an elbow connector: across, up, across, arrowhead at its end
  routeElbow: {
    box: 16,
    body: () => <path d={`M1.5 12.5h6v-9h7${head(14.5, 3.5)}`} />,
  },
  // a curved connector: one S sweep, arrowhead at its end
  routeCurved: {
    box: 16,
    body: () => <path d={`M1.5 13.5c7 0 5-10 13-10${head(14.5, 3.5)}`} />,
  },
  // the tool rail's Shapes and Add Image, in one ink like the tools beside them
  shapesLine: {
    box: 32,
    body: () => (
      <>
        <path d="M12 20H5.5A1.5 1.5 0 0 1 4 18.5v-13A1.5 1.5 0 0 1 5.5 4h13A1.5 1.5 0 0 1 20 5.5V12" />
        <circle cx="20" cy="20" r="8" />
      </>
    ),
  },
  pictureLine: {
    box: 32,
    body: () => (
      <>
        <rect x="4" y="5.5" width="24" height="21" rx="2.5" />
        <path d="M4 22.5l7-7 6.5 6.5 3.5-3.5 7 6.5" />
        <circle cx="21" cy="12" r="2" />
      </>
    ),
  },
  // add a lane: the pool with a green plus over its lower-right corner
  laneAdd: {
    box: 16,
    body: () => <path className="wd-f-paper" d={POOL} />,
    knock: () => <Clear w={1.5} d="M12 9.5v5M9.5 12h5" />,
    badge: () => (
      <path className="wd-s-green" style={{ strokeWidth: 1.5 }} d="M12 9.5v5M9.5 12h5" />
    ),
  },
  // remove a lane: the pool with a red minus over its lower-right corner
  laneRemove: {
    box: 16,
    body: () => <path className="wd-f-paper" d={POOL} />,
    knock: () => <Clear w={1.5} d="M9.5 12h5" />,
    badge: () => <path className="wd-s-red" style={{ strokeWidth: 1.5 }} d="M9.5 12h5" />,
  },
  // templates: a page laid out in blocks (a shaded title band, a blue block
  // and a paper one), the board's starting layouts
  templates: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper" x="3.5" y="4.5" width="25" height="23" />
        <rect className="wd-f-shade" x="3.5" y="4.5" width="25" height="5" />
        <rect className="wd-f-blue-soft wd-s-blue" x="7.5" y="13.5" width="7" height="10" />
        <path d="M18.5 13.5h6M18.5 17.5h6M18.5 21.5h4" />
      </>
    ),
  },
  // Ungroup: Group's two squares pulled apart, no handles round them
  arrangeUngroup: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper" x="3.5" y="3.5" width="12" height="12" />
        <rect className="wd-f-paper" x="16.5" y="16.5" width="12" height="12" />
        <path
          className="wd-s-blue"
          style={{ strokeDasharray: '2 2' }}
          d="M20.5 7.5h4v4M7.5 20.5v4h4"
        />
      </>
    ),
  },
  // Bring to Front: Forward's tan square ahead of two paper ones
  arrangeToFront: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper" x="15.5" y="15.5" width="13" height="13" />
        <rect className="wd-f-paper" x="9.5" y="9.5" width="13" height="13" />
        <rect className="wd-f-tan" x="3.5" y="3.5" width="13" height="13" />
      </>
    ),
  },
  // Send to Back: Backward's tan square behind two paper ones
  arrangeToBack: {
    box: 32,
    body: () => <rect className="wd-f-tan" x="3.5" y="3.5" width="13" height="13" />,
    knock: () => <rect x="9.5" y="9.5" width="19" height="19" />,
    badge: () => (
      <>
        <rect className="wd-f-paper" x="9.5" y="9.5" width="13" height="13" />
        <path className="wd-f-paper" d="M22.5 15.5h6v13h-13v-6h7z" />
      </>
    ),
  },

  // Copy as Picture: two sheets (Copy's shape) with a small picture over
  // their lower-right corner - the selection goes to the clipboard as an image
  copyPicture: {
    box: 16,
    body: () => (
      <>
        <path
          className="wd-f-paper"
          d="M5.5 1.5h7a1 1 0 0 1 1 1v7a1 1 0 0 1-1 1h-7a1 1 0 0 1-1-1v-7a1 1 0 0 1 1-1z"
        />
        <path d="M2.5 4.5v8a1 1 0 0 0 1 1h8" />
      </>
    ),
    knock: () => <rect x="7" y="7" width="9" height="9" rx="1" />,
    badge: () => (
      <>
        <rect className="wd-f-paper" x="8.5" y="8.5" width="7" height="6" />
        <path className="wd-s-blue" d="M8.5 13.5l2-2 2 2 1-1 2 2" />
        <rect x="8.5" y="8.5" width="7" height="6" />
      </>
    ),
  },
  // Paste Style: Format Painter's brush with a small clipboard badge
  pasteStyle: {
    box: 16,
    body: () => (
      <>
        <rect className="wd-f-tan" x="1.5" y="1.5" width="8" height="4.5" rx="0.5" />
        <path d="M1.5 6h8v1.5a1 1 0 0 1-1 1h-6a1 1 0 0 1-1-1zM4.4 8.5v4a1.1 1.1 0 0 0 2.2 0v-4" />
      </>
    ),
    knock: () => <rect x="8" y="7" width="8" height="9" rx="1" />,
    badge: () => (
      <>
        <rect className="wd-f-tan" x="9.5" y="9" width="5.5" height="6.5" rx="0.75" />
        <rect className="wd-f-metal" x="11" y="8" width="2.5" height="2" rx="0.5" />
      </>
    ),
  },
  // Edit Text: a text line with a blue caret standing in it
  editText: {
    box: 16,
    body: () => (
      <>
        <rect className="wd-f-paper" x="1.5" y="3.5" width="13" height="9" rx="1" />
        <path d="M4 8h4" />
        <path className="wd-s-blue" d="M10.5 1.5v13M9 1.5h3M9 14.5h3" />
      </>
    ),
    knock: () => <path style={{ strokeWidth: 4 }} d="M10.5 1.5v13" />,
  },
  // Open Link: the link pills with an outward arrow over their upper right
  openLink: {
    box: 16,
    body: () => (
      <>
        <rect x="1.5" y="5.5" width="8" height="4.5" rx="2.25" />
        <rect x="5.5" y="8" width="8" height="4.5" rx="2.25" />
      </>
    ),
    knock: () => <Clear w={1.2} d="M10.5 5.5l4-4M11.5 1.5h3v3" />,
    badge: () => (
      <path className="wd-s-blue" style={{ strokeWidth: 1.2 }} d="M10.5 5.5l4-4M11.5 1.5h3v3" />
    ),
  },
  // Export PDF: a dog-eared page with a red band across its foot
  pdfPage: {
    box: 16,
    body: () => (
      <>
        <path className="wd-f-paper" d="M3.5 1.5h6l3 3v10h-9z" />
        <path d="M9.5 1.5v3h3" />
        <path className="wd-s-red" style={{ strokeWidth: 2 }} d="M6 11h4" />
      </>
    ),
  },
  // Insert into Slides: a wide slide with its title and two lines under it
  slidePage: {
    box: 16,
    body: () => (
      <>
        <rect className="wd-f-paper" x="1.5" y="3.5" width="13" height="9" />
        <path className="wd-s-blue" d="M4 6h5" />
        <path d="M4 8.5h8M4 10.5h6" />
      </>
    ),
  },
  // Import diagram: a box over two, an arrow coming down into them
  diagramImport: {
    box: 16,
    body: () => (
      <>
        <path d="M4.5 5.5v5M4.5 8h7v2.5" />
        <rect className="wd-f-paper" x="1.5" y="1.5" width="6" height="4" />
        <rect className="wd-f-paper" x="2" y="10.5" width="5" height="4" />
        <rect className="wd-f-paper" x="9" y="10.5" width="5" height="4" />
        <path className="wd-s-blue" d="M11.5 1.5v4.5M9.5 4l2 2 2-2" />
      </>
    ),
  },
  // Reset the timer: an arrow turning back to where it began
  timerReset: {
    box: 16,
    body: () => <path d="M3.5 2v3.5H7M3.7 5.5A5.5 5.5 0 1 1 2.5 9" />,
  },
} satisfies Record<string, Glyph>

export type BoardGlyphName = keyof typeof BOARD_GLYPHS
