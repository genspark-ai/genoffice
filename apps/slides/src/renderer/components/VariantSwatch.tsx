import { SCHEME_SLOTS, type ThemeScheme } from '../theme-variants'

const SHOWN = SCHEME_SLOTS.filter((k) => k.startsWith('accent'))

/** A colour scheme drawn in its own colours: document data, not chrome */
export function VariantSwatch({ scheme }: { scheme: ThemeScheme }) {
  return (
    <span className="variant-swatch" style={{ background: `#${scheme.colors.lt1}` }}>
      {SHOWN.map((k) => (
        <span
          key={k}
          className="variant-swatch-bar"
          style={{ background: `#${scheme.colors[k]}` }}
        />
      ))}
    </span>
  )
}
