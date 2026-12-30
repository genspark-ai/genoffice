import type { ButtonHTMLAttributes } from 'react'
import type { SmartArtChoice } from '../../../../../packages/pptx-engine/src/smartart-layout'
import { SmartArtPreview } from './gallery-previews'
import type { ShapeStylePreset } from './ribbon-shared'

type ButtonProps = ButtonHTMLAttributes<HTMLButtonElement> & { [data: `data-${string}`]: unknown }

/** A gallery tile: a picture of the choice; its name is the tooltip and the accessible name */
export function Tile({
  name,
  active = false,
  className,
  children,
  ...button
}: ButtonProps & { name: string; active?: boolean }) {
  return (
    <button
      className={`rb-tile${className ? ` ${className}` : ''}${active ? ' active' : ''}`}
      data-tip={name}
      aria-label={name}
      {...button}
    >
      <span className="rb-tile-art" aria-hidden="true">
        {children}
      </span>
      <span className="rb-tile-name">{name}</span>
    </button>
  )
}

/** The tiles of a SmartArt gallery; the caller's panel is the grid */
export function SmartArtTiles<T extends { layout: SmartArtChoice }>({
  items,
  label,
  tileProps,
}: {
  items: readonly T[]
  label: (item: T) => string
  tileProps: (item: T) => ButtonProps
}) {
  return (
    <>
      {items.map((item) => (
        <Tile key={item.layout} name={label(item)} {...tileProps(item)}>
          <SmartArtPreview layout={item.layout} width={80} />
        </Tile>
      ))}
    </>
  )
}

/** One column per colour, one row per kind of style */
export function ShapeStyleTiles({
  styles,
  isActive,
  onPick,
  onPreview,
}: {
  styles: readonly ShapeStylePreset[]
  isActive: (style: ShapeStylePreset) => boolean
  onPick: (style: ShapeStylePreset) => void
  /** Hover preview of a quick-style cell; null restores the committed look */
  onPreview?: (style: ShapeStylePreset | null) => void
}) {
  return (
    <>
      {styles.map((s, i) => (
        <Tile
          key={i}
          className="ctx-style-cell"
          name={`${s.fill} / ${s.stroke}${s.dash ? ` (${s.dash})` : ''}`}
          active={isActive(s)}
          // like the fill swatches: the pick leaves the caret in the text being edited
          onMouseDown={(e) => e.preventDefault()}
          onMouseEnter={() => onPreview?.(s)}
          onMouseLeave={() => onPreview?.(null)}
          onClick={() => {
            onPreview?.(null)
            onPick(s)
          }}
        >
          <span
            className="rb-style-sample"
            style={{
              background: s.fill,
              borderColor: s.stroke,
              borderStyle: s.dash ? 'dashed' : 'solid',
            }}
          />
        </Tile>
      ))}
    </>
  )
}
