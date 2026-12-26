import type { ReactNode } from 'react'
import { PENCIL_GRAIN_ALPHA, pencilGrain } from './ink-grain'
import type { InkPenGlyphKind } from './ink-pen-barrel'

/** near-white and near-black inks need an edge to show on the menu's surface */
const needsEdge = (hex: string) => {
  const rgb = [0, 2, 4].map((i) => parseInt(hex.slice(i, i + 2), 16))
  return Math.min(...rgb) >= 0xd0 || Math.max(...rgb) <= 0x60
}

const PENCIL_SAMPLE = [
  { x: 6, y: 20 },
  { x: 138, y: 20 },
]

/** a stroke of this pen at its real width */
function InkPenPreview({ kind, color, width, highlighterAlpha }: InkPenLook) {
  const grain = kind === 'pencil' ? pencilGrain(PENCIL_SAMPLE, width, true) : null
  return (
    <svg
      className={`ink-pen-preview ${needsEdge(color) ? 'edged' : ''}`}
      viewBox="0 0 144 40"
      fill="none"
      stroke={`#${color}`}
      strokeLinecap={kind === 'highlighter' ? 'butt' : 'round'}
      aria-hidden
    >
      {grain ? (
        <path d={grain.d} strokeWidth={grain.speck} strokeOpacity={PENCIL_GRAIN_ALPHA} />
      ) : kind === 'highlighter' ? (
        <path d="M4 20H140" strokeWidth={width} strokeOpacity={highlighterAlpha} />
      ) : (
        <path d="M10 20C30 9 50 9 72 20S114 31 134 20" strokeWidth={width} />
      )}
    </svg>
  )
}

interface InkPenLook {
  kind: InkPenGlyphKind
  /** hex without '#' */
  color: string
  width: number
  highlighterAlpha: number
}

interface InkPenPropertiesProps extends InkPenLook {
  widths: readonly number[]
  colors: readonly string[]
  thicknessLabel: string
  colorsLabel: string
  widthTip: (width: number) => string
  onWidth: (width: number) => void
  onColor: (hex: string) => void
  /** the app's own commands (More Colors, Delete), `InkPenRule` between them */
  children: ReactNode
}

export const InkPenRule = () => <div className="ink-pen-rule" />

/** What a pen's drop-down holds (Docs and Slides ▸ Draw ▸ Pens). The panel is
 *  the app's own, with the classes `ink-pen-pop ink-pen-props` (ink-pens.css). */
export function InkPenProperties({
  widths,
  colors,
  thicknessLabel,
  colorsLabel,
  widthTip,
  onWidth,
  onColor,
  children,
  ...look
}: InkPenPropertiesProps) {
  return (
    <>
      <InkPenPreview {...look} />
      <InkPenRule />
      <div className="ink-widths" role="group" aria-label={thicknessLabel}>
        {widths.map((w, i) => (
          <button
            key={w}
            className={`ink-width ${look.width === w ? 'active' : ''}`}
            data-tip={widthTip(w)}
            aria-label={widthTip(w)}
            aria-pressed={look.width === w}
            onClick={() => onWidth(w)}
          >
            <span className="ink-width-dot" style={{ width: 4 + i * 4, height: 4 + i * 4 }} />
          </button>
        ))}
      </div>
      <InkPenRule />
      <div className="ink-pen-section">{colorsLabel}</div>
      <div className="ink-pen-grid">
        {colors.map((hex) => (
          <button
            key={hex}
            className={`ink-swatch ${look.color === hex ? 'active' : ''}`}
            style={{ background: `#${hex}` }}
            data-tip={`#${hex}`}
            aria-label={`#${hex}`}
            aria-pressed={look.color === hex}
            onClick={() => onColor(hex)}
          />
        ))}
      </div>
      <InkPenRule />
      {children}
    </>
  )
}
