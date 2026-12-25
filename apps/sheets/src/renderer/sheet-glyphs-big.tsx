import type { Glyph } from '@genoffice/ui/word-glyph'

/**
 * Large-button (32px) drawings of commands whose small form is a Fluent icon.
 * Fluent's 32px artboard draws a 2 to 2.4px line beside the 1px drawn glyphs,
 * so on a large button every glyph is drawn on the 32 grid (the suite's rule:
 * Fluent only in the 16 / 20 slots). Same rules as the rest: one 1px line on
 * half units, paper surfaces in `.wd-f-paper`, blue only for the accent, a
 * corner badge knocked clear of the outline.
 */

/** Data ▸ Filter: the funnel Sort & Filter and Advanced draw, at full size */
const FUNNEL = 'M4.5 5.5h23l-9 11v11l-5-3.5v-7.5z'

/** Find & Select: the magnifier (Docs' Find), lens and handle as outlines */
const LENS = { cx: 13.5, cy: 13.5, r: 9 }
const HANDLE = 'M20.3 22.4l2.1-2.1 6.4 6.4a1.5 1.5 0 0 1-2.1 2.1z'

export const BIG_GLYPHS = {
  findSelectBig: {
    box: 32,
    body: () => (
      <>
        <circle className="wd-f-paper" {...LENS} />
        <path className="wd-f-paper" d={HANDLE} />
      </>
    ),
  },
  // Formulas ▸ AutoSum: Σ, the outline of Home's small AutoSum (Fluent's Σ)
  autosumBig: {
    box: 32,
    body: () => <path d="M24.5 5.5h-17l9.5 10.5-9.5 10.5h17" />,
  },
  filterBig: {
    box: 32,
    body: () => <path className="wd-f-paper" d={FUNNEL} />,
  },
  // Shape Format ▸ Size & Properties: a shape inside the corner marks of its
  // frame, a blue arrow pulling the frame out
  sizePropsBig: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper" x="3.5" y="14.5" width="14" height="14" />
        <path d="M3.5 10.5v-4a3 3 0 0 1 3-3h6M18.5 3.5h7a3 3 0 0 1 3 3v6M28.5 18.5v7a3 3 0 0 1-3 3h-4" />
        <path className="wd-s-blue" d="M20.5 11.5l5-5M21.5 6.5h4v4" />
      </>
    ),
  },
  // Chart Design ▸ Stacked: three stacked columns on the 32 grid
  chartStackedBig: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-shade" x="4.5" y="12.5" width="6" height="6" />
        <rect className="wd-f-blue wd-s-blue" x="4.5" y="18.5" width="6" height="9" />
        <rect className="wd-f-shade" x="12.5" y="5.5" width="6" height="9" />
        <rect className="wd-f-blue wd-s-blue" x="12.5" y="14.5" width="6" height="13" />
        <rect className="wd-f-shade" x="20.5" y="15.5" width="6" height="5" />
        <rect className="wd-f-blue wd-s-blue" x="20.5" y="20.5" width="6" height="7" />
        <path d="M2.5 27.5h27" />
      </>
    ),
  },
  // Insert ▸ Screenshot: the Slides ribbon's drawing, a dashed capture
  // rectangle being dragged out by a blue crosshair past its lower-right corner
  screenshotBig: {
    box: 32,
    body: () => (
      <>
        <rect
          className="wd-f-paper"
          style={{ strokeDasharray: '2 2' }}
          x="2.5"
          y="4.5"
          width="21"
          height="17"
        />
        <path className="wd-s-blue" d="M25.5 18.5v4M25.5 26.5v4M19.5 24.5h4M27.5 24.5h3" />
      </>
    ),
  },
} satisfies Record<string, Glyph>
