/** the ink tools of the Draw tab's pen gallery (Docs and Slides) */
export type InkPenGlyphKind = 'pen' | 'pencil' | 'highlighter'

/* One family, the way pen trays are drawn across the industry (Office, WPS,
 * Apple's PencilKit and Freeform): every tool is the same close-up of a tip
 * pointing down at its ink — the same barrel, size and line weight — and only
 * the tip's own shape tells a pen from a pencil from a highlighter. The part
 * that lays ink (nib, lead, chisel) is the one filled area; the rest stays a
 * line drawing, so the glyph sits as lightly as the line icons beside it.
 *
 * Drawn on a 22-unit grid — the size the ribbon renders it at — with every
 * straight edge on a whole or half unit, so at 22px the lines land on device
 * pixels instead of straddling them (a 24-unit drawing scaled to 22px blurs
 * each one). */
const GLYPH: Record<InkPenGlyphKind, { lines: string; tip: string }> = {
  // barrel, a short collar, a tapered nib
  pen: {
    lines: 'M7 3.5V8.5H15V3.5M7 8.5L8 11M15 8.5L14 11',
    tip: 'M8 11H14L12 17.4a1.05 1.05 0 0 1-2 0Z',
  },
  // barrel, the scalloped edge of its paint, bare sharpened wood, the lead
  pencil: {
    lines: 'M7 3.5V8.5q2 2.2 4 0q2 2.2 4 0V3.5M7 8.5L9.2 14M15 8.5L12.8 14',
    tip: 'M9.2 14H12.8L11 18.5Z',
  },
  // barrel, a short collar, a chisel
  highlighter: {
    lines: 'M7 3.5V8.5H15V3.5M7 8.5L8 11M15 8.5L14 11',
    tip: 'M8 11H14V18.5L8 16Z',
  },
}

/** 1.15px on screen at any size: `non-scaling-stroke` takes the width in CSS
 *  px, and the attribute on the path outranks an app's `svg { stroke-width }`
 *  pin, which is written for that app's own icon grid */
const LINE = { strokeWidth: 1.15, vectorEffect: 'non-scaling-stroke' } as const

/**
 * A pen-gallery tool. The outline is always the surrounding ink
 * (`currentColor`); the pen's own colour fills its tip alone, read from
 * `--ink-pen-color` on an ancestor, so a pale ink (the yellow highlighter,
 * white) and a dark one (black on the dark theme) both keep their shape.
 * Without the variable the glyph is a plain line icon.
 */
export function InkPenGlyph({ kind, size = 22 }: { kind: InkPenGlyphKind; size?: number }) {
  return (
    <svg
      className="ink-pen-glyph-svg"
      width={size}
      height={size}
      viewBox="0 0 22 22"
      fill="none"
      stroke="currentColor"
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden
    >
      <path d={GLYPH[kind].lines} {...LINE} />
      <path d={GLYPH[kind].tip} {...LINE} style={{ fill: 'var(--ink-pen-color, none)' }} />
    </svg>
  )
}
