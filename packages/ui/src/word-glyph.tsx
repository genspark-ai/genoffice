import { useId, type ReactNode } from 'react'

/**
 * One hand-drawn ribbon glyph, for the commands Fluent has no icon of the
 * same meaning for: line art on Office's own grid (16 units drawn at 16px, 32
 * units at 32px, one 1px line). Fills and coloured strokes use the `wd-f-*` /
 * `wd-s-*` classes (packages/ui/src/word-glyph.css), which read the
 * --wd-ico-* chrome tokens in tokens.css.
 *
 * A corner badge (a +, a check, an arrow, a lock...) keeps the main shape at
 * full size and sits over its corner: `badge` draws it, and `knock` draws the
 * clearance around it (any filled shape). Everything in `body` is cut away
 * under `knock`, so the outline stops short of the badge with a clean gap -
 * the badge never touches a line, whatever the ribbon colour behind it. Never
 * paint a white shape over a line to fake that gap: it shows on a dark band.
 */
export type Glyph = {
  box: 16 | 32
  body: (accent?: string) => ReactNode
  badge?: (accent?: string) => ReactNode
  knock?: () => ReactNode
}

/**
 * Draws one Glyph: 1px round-capped line in currentColor, the knock-out mask
 * when it has a badge. `accent` is the colour bar of a colour button, a
 * document colour the user picked, painted as given. `small` marks a
 * letterform drawn at text size (the app's stylesheet keeps it unscaled).
 */
export function WordGlyph({
  glyph: g,
  accent,
  small,
  size,
}: {
  glyph: Glyph
  // `| undefined` spelled out: a wrapper forwards its own optional props, and
  // some apps build with exactOptionalPropertyTypes
  accent?: string | undefined
  small?: boolean | undefined
  /**
   * Optional: draw the glyph at this many px instead of its box (a 32-unit
   * glyph on a 16px stack row, a 16-unit one on an 18px Font row). The line
   * stays 1px on screen: stroke-width is box / size in viewBox units.
   */
  size?: number | undefined
}) {
  // a per-instance id: every icon on the ribbon carries its own mask
  const knockId = `wdk${useId().replace(/:/g, '')}`
  const px = size ?? g.box
  return (
    <svg
      className="wd-icon"
      data-fl-size={g.box}
      data-small={small ? '' : undefined}
      data-px={size == null ? undefined : size}
      style={{ width: px, height: px, strokeWidth: g.box / px }}
      viewBox={`0 0 ${g.box} ${g.box}`}
      fill="none"
      stroke="currentColor"
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden
    >
      {g.knock ? (
        <>
          <defs>
            <mask id={knockId} maskUnits="userSpaceOnUse" x="0" y="0" width={g.box} height={g.box}>
              <rect width={g.box} height={g.box} fill="white" stroke="none" />
              <g fill="black" stroke="black" strokeWidth={0}>
                {g.knock()}
              </g>
            </mask>
          </defs>
          <g mask={`url(#${knockId})`}>{g.body(accent)}</g>
        </>
      ) : (
        g.body(accent)
      )}
      {g.badge?.(accent)}
    </svg>
  )
}
