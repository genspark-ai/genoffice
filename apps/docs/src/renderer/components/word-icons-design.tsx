import type { Glyph } from '@genoffice/ui/word-glyph'

/** Docs' own drawings for this tab (see word-icons.tsx for the grid and colour classes) */
export const DESIGN_GLYPHS = {
  // ---- Document Formatting ----
  // Themes: Word's composition - a large "Aa" over a row of three theme
  // colour squares (red, orange, blue) - set on the GenOffice page, with a
  // clean letterform and evenly spaced squares
  designThemes: {
    box: 32,
    body: () => (
      <>
        <path className="wd-f-paper" d="M6.5 2.5h13l6 6v21h-19z" />
        <path d="M19.5 2.5v6h6" />
        <path d="M9.5 18.5 13 7.5l3.5 11M10.6 15h4.8" />
        <path d="M18 12.1c.5-.4 1.2-.6 2-.6 1.4 0 2.2.8 2.2 2.2v4.8M22.2 14.8h-2c-1.5 0-2.4.7-2.4 1.9s.8 1.8 1.9 1.8c1.2 0 2.2-.8 2.5-2" />
        <g style={{ stroke: 'none' }}>
          <rect className="wd-f-red" x="9" y="22" width="4" height="4" />
          <rect className="wd-f-orange-mark" x="14" y="22" width="4" height="4" />
          <rect className="wd-f-blue" x="19" y="22" width="4" height="4" />
        </g>
      </>
    ),
  },
  // Colors: a palette of four colour squares in a plain 2x2 grid (blue, white,
  // yellow, pink), split by plain ink lines - the generic swatch-grid idea,
  // without Word's coloured inner edges
  designColors: {
    box: 32,
    body: () => (
      <>
        <g style={{ stroke: 'none' }}>
          <rect className="wd-f-blue-light" x="3" y="3" width="13" height="13" />
          <rect className="wd-f-paper" x="16" y="3" width="13" height="13" />
          <rect className="wd-f-tan" x="3" y="16" width="13" height="13" />
          <rect className="wd-f-pink" x="16" y="16" width="13" height="13" />
        </g>
        <rect x="2.5" y="2.5" width="27" height="27" rx="1" />
        <path d="M16 2.5v27M2.5 16h27" />
      </>
    ),
  },
  // Fonts: a tall thin "A" beside a smaller "a", both in the outline grey
  designFonts: {
    box: 32,
    body: () => (
      <>
        <path d="M2.5 24.5 9.5 7.5l7 17M5.2 18h8.6" />
        <path d="M20.5 15.4c.9-.6 1.9-.9 3.1-.9 2.2 0 3.4 1.2 3.4 3.3v6.7M27 19h-3.2c-2.4 0-3.8 1-3.8 2.7s1.2 2.8 3 2.8c1.9 0 3.4-1.2 4-3.2" />
      </>
    ),
  },
  // Paragraph Spacing: Word's composition - text lines with a brush lying
  // diagonally across their lower right, blue head down-left. Ours: even
  // lines that stop short of the brush, a straight handle and a plain
  // leaf-shaped head
  designParagraphSpacing: {
    box: 16,
    body: () => (
      <>
        {/* at 16px a brush needs all three parts to read: a solid handle, a
            metal band and a broad blue head */}
        <path d="M1.5 4.5h7M1.5 7.5h4.5M1.5 10.5h2.5M1.5 13.5h1.5" />
        <path d="M13.8 2.2 11.2 4.8" style={{ strokeWidth: 1.8 }} />
      </>
    ),
    // the metal band hides the end of the handle
    knock: () => <path d="M11.5 3.8l1.4 1.4-2.6 2.6-1.4-1.4z" />,
    badge: () => (
      <>
        <path className="wd-f-paper" d="M11.5 3.8l1.4 1.4-2.6 2.6-1.4-1.4z" />
        <path
          className="wd-f-blue"
          style={{ stroke: 'none' }}
          d="M8.7 6.2l1.8 1.8c-.5 2.5-2.6 4.8-5.9 5.6.6-3.3 2.4-5.6 4.1-7.4z"
        />
      </>
    ),
  },
  // Set as Default: a green check inside a thin green circle
  designSetDefault: {
    box: 16,
    body: () => (
      <>
        <circle className="wd-s-green" cx="8" cy="8" r="6.3" />
        <path className="wd-s-green" d="m5.3 8.2 1.8 1.8 3.6-3.9" />
      </>
    ),
  },

  // ---- Page Background (the Insert tab's dog-eared page) ----
  // Watermark: Word's placement - a large faded pink "A" tilted with its
  // apex to the upper left across the page - drawn as a clean, straight
  // letterform
  designWatermark: {
    box: 32,
    body: () => (
      <>
        <path className="wd-f-paper" d="M6.5 2.5h13l6 6v21h-19z" />
        <path d="M19.5 2.5v6h6" />
        <path
          className="wd-s-red"
          style={{ opacity: 0.6 }}
          d="M12.5 25.5 10.5 9.5l13 10M11.8 19.9l7.2-3.9"
        />
      </>
    ),
  },
  // Page Color: Word's placement - a paint bucket at the page's left edge,
  // tipped with its mouth toward the page, paint running out. Ours: a
  // tapered bucket with a round bail over the mouth, a blue paint line
  // inside and a single drop. A picked colour (`accent`) fills the foot of the
  // page, inside its outline; without one the page is plain
  designPageColor: {
    box: 32,
    body: (accent) => (
      <>
        <path className="wd-f-paper" style={{ stroke: 'none' }} d="M6.5 2.5h13l6 6v21h-19z" />
        {accent && (
          <rect x="6.5" y="25" width="19" height="4.5" style={{ fill: accent, stroke: 'none' }} />
        )}
        <path d="M6.5 2.5h13l6 6v21h-19z" />
        <path d="M19.5 2.5v6h6" />
        {/* the bucket stands clear of the page edges, paper all round it */}
        <path d="M13 10.5a3.9 3.9 0 0 1 5.5 5.5" />
        <path className="wd-f-paper" d="M13 10.5l5.5 5.5-5.5 4.5-4-4z" />
        <path className="wd-s-blue" d="M12.5 12.8l3.2 3.2" />
        <path
          className="wd-f-blue-mark"
          style={{ stroke: 'none' }}
          d="M21 19c.9 1.4 1.8 2.5 1.8 3.5a1.8 1.8 0 0 1-3.6 0c0-1 .9-2.1 1.8-3.5z"
        />
      </>
    ),
  },
  // Page Borders: Word's composition - an orange frame that follows the page
  // outline, fold included - set inside the GenOffice page silhouette. The
  // frame steps round the fold, one unit of paper clear of its lines.
  designPageBorders: {
    box: 32,
    body: () => (
      <>
        <path className="wd-f-paper" d="M6.5 2.5h13l6 6v21h-19z" />
        <path d="M19.5 2.5v6h6" />
        <path
          className="wd-f-orange-band"
          style={{ stroke: 'none', fillRule: 'evenodd' }}
          d="M8 4h10v6h6v18H8zM10 6v20h12V12h-6V6z"
        />
      </>
    ),
  },
} satisfies Record<string, Glyph>
