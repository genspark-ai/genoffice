import type { ThemeColorPick } from '@genoffice/ui'
import { armColorInput } from '../color-input'
import { ColorDropdown } from './ColorDropdown'

/** The shared colour list as the format panes use it: always a colour, never Automatic. */
export function ColorWell({
  value,
  label,
  onPick,
}: {
  /** current color (#rrggbb) */
  readonly value: string
  readonly label: string
  /** `theme` is set when a cell of the document's theme grid was picked */
  readonly onPick: (hex: string, theme?: ThemeColorPick) => void
}): React.JSX.Element {
  return (
    <span
      className="fp-color"
      data-tip={label}
      onPointerDown={(e) => {
        // the system colour panel reports a pick even when it is the colour already shown
        if (e.target instanceof HTMLInputElement) armColorInput(e.target)
      }}
    >
      <ColorDropdown
        value={value.replace('#', '').toUpperCase()}
        ariaLabel={label}
        onPick={(hex, theme) => {
          if (hex) onPick(`#${hex}`, theme)
        }}
      />
    </span>
  )
}
