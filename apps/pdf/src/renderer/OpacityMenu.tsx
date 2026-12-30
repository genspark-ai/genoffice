import type { ReactElement, RefObject } from 'react'
import type { LocalImageEdit } from './ImageEditLayer'

/** percent transparent */
const OPACITY_PRESETS = [0, 15, 30, 50, 65, 80, 95]

/**
 * The transparency a pick would replace: 0 while the picture's pixels are used
 * as they are, null when a level was set without recording it.
 */
export function currentTransparency(edit: LocalImageEdit | undefined): number | null {
  if (edit?.opacityBase === undefined) return 0
  return edit.opacityPct ?? null
}

/** Transparency presets fold-out inside the image selection popup */
export function OpacityMenu({
  menuRef,
  label,
  current,
  onPick,
}: {
  menuRef?: RefObject<HTMLDivElement | null>
  label: string
  current: number | null
  onPick: (pct: number) => void
}): ReactElement {
  return (
    <div ref={menuRef} className="pdf-opacity-menu" role="menu" aria-label={label}>
      {OPACITY_PRESETS.map((p) => (
        <button
          key={p}
          type="button"
          role="menuitemradio"
          aria-checked={current === p}
          className={current === p ? 'active' : ''}
          onClick={() => onPick(p)}
        >
          {p}%
        </button>
      ))}
    </div>
  )
}
