import type { Glyph } from '@genoffice/ui/word-glyph'

/**
 * The board's own hand-drawn glyphs: commands that no Fluent icon and no
 * other app's drawing carries (connector routes, line jumps, swimlanes,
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

export const BOARD_GLYPHS = {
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
  // line jumps: a level line hopping a blue upright one
  jumps: {
    box: 16,
    body: () => (
      <>
        <path className="wd-s-blue" d="M8 1.5v4M8 10.5v4" />
        <path d="M1.5 8.5h3.5a3 3 0 0 1 6 0h3.5" />
      </>
    ),
  },
  // clock with a rewind arrow: version history (same glyph family as the
  // shell tab-strip entry and the other ribbons, 2026-12-24)
  versions: {
    box: 16,
    body: () => <path d="M8 5v3l2.1 1.3M14 8a6 6 0 1 1-1.1-3.4M12.3 1.7v2.4h-2.4" />,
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
        <rect className="wd-f-blue-soft" x="8.5" y="8.5" width="7" height="6" />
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
} satisfies Record<string, Glyph>

export type BoardGlyphName = keyof typeof BOARD_GLYPHS
