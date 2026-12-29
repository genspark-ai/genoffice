import type { Glyph } from '@genoffice/ui/word-glyph'

/**
 * The Format Pane button and the tabs of the Format Picture pane: our own
 * drawings on the shared 32-unit grid (see word-icons.tsx).
 */
export const PANE_GLYPHS = {
  // Format Pane: the bucket of Graphics Fill beside a blue brush
  formatPane: {
    box: 32,
    body: () => (
      <>
        <path d="M7.5 9V5a3 3 0 0 1 6 0v3" />
        <path className="wd-f-paper" d="M11 4.5l8 8-8 8-8-8z" />
      </>
    ),
    knock: () => <path d="M31 8L21 22a6 6 0 0 1-12 9h9a8 8 0 0 0 7-6L32 12z" />,
    badge: () => (
      <>
        <path className="wd-f-paper" d="M28.8 10.2l-8.3 11 2.8 2.2 7-11.7a1 1 0 0 0-1.5-1.5z" />
        <path
          className="wd-f-blue wd-s-blue"
          d="M20.5 21.2l2.8 2.2c.5 3.5-3.3 6-8.3 4.8 2.3-1 2-5.8 5.5-7z"
        />
      </>
    ),
  },
  // Fill & Line: a tipped bucket, a blue drop leaving its lip
  paneFill: {
    box: 32,
    body: () => (
      <>
        <path d="M9.5 12V6.5a4 4 0 0 1 8 0V10" />
        <path className="wd-f-paper" d="M13.5 6.5l10 10-10 10-10-10z" />
        <path
          className="wd-f-blue wd-s-blue"
          d="M18.5 11.5c6-.5 9.5 3 9.5 8.5v5.5c-3 0-3.5-2.5-4.5-9z"
        />
      </>
    ),
  },
  // Layout & Properties: a measured box, a blue four-way arrow inside it
  paneLayout: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper" x="9.5" y="9.5" width="19" height="19" />
        <path d="M9.5 2.5v4M28.5 2.5v4M9.5 4.5h19M2.5 9.5h4M2.5 28.5h4M4.5 9.5v19" />
        <path
          className="wd-s-blue"
          d="M19 12.5v13M12.5 19h13M17 14.5l2-2 2 2M17 23.5l2 2 2-2M14.5 17l-2 2 2 2M23.5 17l2 2-2 2"
        />
      </>
    ),
  },
  // Text Fill & Outline: a filled A over a bar of its colour
  paneTextFill: {
    box: 32,
    body: () => (
      <>
        <path d="M7.5 21.5L15 4.5h2l7.5 17M10.6 15.5h10.8" style={{ strokeWidth: 2.4 }} />
        <rect className="wd-f-blue wd-s-blue" x="5.5" y="25.5" width="21" height="3" />
      </>
    ),
  },
  // Text Effects: an outlined A and its fading reflection
  paneTextEffects: {
    box: 32,
    body: () => (
      <>
        <path
          className="wd-f-paper wd-s-blue"
          d="M5.5 19.5l8-17h5l8 17h-4.6l-1.7-4h-8.4l-1.7 4zM13.4 12h5.2L16 5.8z"
        />
        <path
          className="wd-s-blue"
          style={{ opacity: 0.45 }}
          d="M5.5 22.5l3.2 7M26.5 22.5l-3.2 7M10.1 22.5l1.7 4h8.4l1.7-4"
        />
      </>
    ),
  },
  // Picture: the Insert tab's picture
  panePicture: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="5.5" width="27" height="21" />
        <path
          className="wd-f-blue-light"
          style={{ stroke: 'none' }}
          d="M2.5 26.5v-5l7-7 7 7 4-4 9 8.5v.5z"
        />
        <path className="wd-s-blue-fill" d="M2.5 21.5l7-7 7 7 4-4 9 8.5" />
        <circle className="wd-f-orange-mark" cx="22.5" cy="11" r="2.2" style={{ stroke: 'none' }} />
        <rect x="2.5" y="5.5" width="27" height="21" />
      </>
    ),
  },
} satisfies Record<string, Glyph>
