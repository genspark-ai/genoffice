import { FL_SMALL } from './ribbon-metrics'

/**
 * Path data for one Fluent UI System Icon, keyed by the artboard sizes the
 * package ships (12 / 16 / 20 / 24 / 28 / 32 / 48). Each app generates its own
 * table of these with `packages/ui/scripts/build-fluent-icons.mjs`.
 */
export type FluentArtboards = Partial<Record<number, string[]>>

/** an app's generated icon table: its own key -> every artboard of one Fluent icon */
export type FluentIconTable = Record<string, FluentArtboards>

/** the artboard to draw at `size`: the exact one, else the nearest, preferring the larger */
export function fluentArtboard(sizes: FluentArtboards, size: number): [number, string[]] {
  const exact = sizes[size]
  if (exact) return [size, exact]
  // scaling a larger artboard down keeps it crisp
  const keys = Object.keys(sizes)
    .map(Number)
    .sort((a, b) => Math.abs(a - size) - Math.abs(b - size) || b - a)
  // (non-null: a generated table only holds keys with at least one artboard;
  // spelled out for apps that build with noUncheckedIndexedAccess)
  const nearest = keys[0]!
  return [nearest, sizes[nearest]!]
}

/**
 * A ribbon glyph from Microsoft's Fluent UI System Icons, drawn at the Office
 * ribbon's own size (FL_BIG / FL_SMALL / FL_STACK, see ribbon-metrics.ts).
 * `accent` paints the colour part of a colour button (font colour bar,
 * highlighter tip) under the outline; that colour is document data the user
 * picked, not chrome.
 *
 * Apps wrap it with their own generated table, so a key that is not in the
 * table is a type error:
 *
 *   const Icon = (p: FluentIconProps<MyIconName>) => <FluentIcon table={MY_ICONS} {...p} />
 */
export interface FluentIconProps<Name extends string> {
  name: Name
  size?: number
  accent?: { name: Name; color: string }
}

export function FluentIcon<Name extends string>({
  table,
  name,
  size = FL_SMALL,
  accent,
}: FluentIconProps<Name> & { table: Record<Name, FluentArtboards> }) {
  const [box, paths] = fluentArtboard(table[name], size)
  const accentPaths = accent ? fluentArtboard(table[accent.name], box)[1] : null
  return (
    <svg
      className="fl-icon"
      data-fl-size={size}
      style={{ width: size, height: size }}
      viewBox={`0 0 ${box} ${box}`}
      fill="currentColor"
      aria-hidden
    >
      {accentPaths?.map((d, i) => (
        <path key={`a${i}`} d={d} style={{ fill: accent!.color }} />
      ))}
      {paths.map((d, i) => (
        <path key={i} d={d} />
      ))}
    </svg>
  )
}
