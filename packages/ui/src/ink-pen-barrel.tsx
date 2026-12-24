import type { InkPenGlyphKind } from './ink-pen-glyph'

/* Shared from Docs (apps/docs/src/renderer/components/ink-pen-barrel.tsx)
 * so every Draw tab shows the same tray. The pen tray, drawn the way
 * Word lays it out: each tool is a whole pen standing upright with its tip down, and the barrel itself is
 * painted in the pen's ink, so the row reads as the inks you can pick up.
 * Our own drawing on a 20 x 50 grid (the size the tray renders it at): a
 * barrel with a rounded cap, then the part that lays the ink —
 *   pen:         a bare cone ending in an ink-coloured nib
 *   pencil:      faceted paint with a scalloped edge, bare wood, a lead point
 *   highlighter: a wider barrel, a stepped neck, an ink-coloured chisel
 * The ink is `--ink-pen-color` (document data, set by the slot); everything
 * else is chrome: the outline is `currentColor` and the bare parts are left
 * unfilled, so the tray's field shows through in either theme. The outline
 * runs round every inked area, so a pale ink (yellow, white) keeps its shape
 * on the white field and a black one keeps it on the dark field. */
const BARREL: Record<
  InkPenGlyphKind,
  { body: string; bare: string; tip: string; facets?: string }
> = {
  pen: {
    body: 'M2.5 31V4.5Q2.5 2 5 2H15Q17.5 2 17.5 4.5V31Z',
    bare: 'M2.5 31L8 42.5H12L17.5 31',
    tip: 'M8 42.5L9.2 47Q10 48.5 10.8 47L12 42.5Z',
  },
  pencil: {
    body: 'M2.5 29V4.5Q2.5 2 5 2H15Q17.5 2 17.5 4.5V29Q15 31.8 12.5 29Q10 31.8 7.5 29Q5 31.8 2.5 29Z',
    facets: 'M7.5 2.5V29M12.5 2.5V29',
    bare: 'M2.5 29L10 48.5L17.5 29',
    tip: 'M7.85 43H12.15L10 48.5Z',
  },
  highlighter: {
    body: 'M1.5 28V4.5Q1.5 2 4 2H16Q18.5 2 18.5 4.5V28Z',
    bare: 'M1.5 28L5 33.5V37.5H15V33.5L18.5 28',
    tip: 'M6 37.5V47.5L14 44.5V37.5Z',
  },
}

/** 1.2px on screen at whatever size CSS gives the glyph */
const LINE = { strokeWidth: 1.2, vectorEffect: 'non-scaling-stroke' } as const
const INK = { fill: 'var(--ink-pen-color, none)' }

/** A tray pen (Docs / Slides ribbon ▸ Draw ▸ Pens). Rendered 20 x 50; the compact
 *  ribbon shrinks it through CSS (the viewBox scales, the line stays 1.2px). */
export function InkPenBarrel({ kind }: { kind: InkPenGlyphKind }) {
  const g = BARREL[kind]
  return (
    <svg
      className="ink-pen-barrel"
      width={20}
      height={50}
      viewBox="0 0 20 50"
      fill="none"
      stroke="currentColor"
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden
    >
      <path d={g.body} {...LINE} style={INK} />
      {/* the paint's facet edges: a softened outline, so they read on a pale
          barrel without drawing a hard stripe across it */}
      {g.facets && <path d={g.facets} {...LINE} strokeOpacity={0.4} />}
      <path d={g.bare} {...LINE} />
      <path d={g.tip} {...LINE} style={INK} />
    </svg>
  )
}
