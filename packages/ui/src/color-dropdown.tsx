import { useRef, useState, type ReactElement } from 'react'
import { ColorPicker, type ColorPickerStrings, type ThemeColorPick } from './color-picker'
import { useDismissablePopover, useEscapeLayer } from './popover-dismiss'

/** A colour list in a dialog: the field shows the colour, or Automatic, and opens the palette.
    Styled by dialog.css. */
export function ColorDropdown({
  name,
  value,
  autoLabel,
  ariaLabel,
  disabled,
  strings,
  paletteClassName,
  onPick,
}: {
  name?: string | undefined
  /** RRGGBB; null is Automatic */
  value: string | null
  /** offers a choice without a colour (Automatic, No Color) at the top of the palette */
  autoLabel?: string | undefined
  ariaLabel: string
  disabled?: boolean | undefined
  /** the palette's words in the app's language */
  strings: Omit<ColorPickerStrings, 'auto'>
  paletteClassName?: string | undefined
  /** a cell of the document's theme grid also gives its theme link */
  onPick: (hex: string | null, theme?: ThemeColorPick) => void
}): ReactElement {
  const [open, setOpen] = useState(false)
  const wrap = useRef<HTMLSpanElement>(null)
  const trigger = useRef<HTMLButtonElement>(null)
  // the system colour panel takes the window's focus: the palette has to outlive that
  const choosing = useRef(false)
  const close = () => {
    choosing.current = false
    setOpen(false)
  }
  useDismissablePopover(
    open,
    () => {
      if (!choosing.current || document.hasFocus()) close()
    },
    { inside: () => [wrap.current] },
  )
  useEscapeLayer(open, () => {
    close()
    trigger.current?.focus()
  })
  return (
    <span
      className="gs-dd color-dd"
      ref={wrap}
      onBlur={(e) => {
        if (!open || wrap.current?.contains(e.relatedTarget)) return
        // the system colour panel takes the focus without naming another element
        if (e.relatedTarget || !choosing.current) close()
      }}
    >
      <button
        ref={trigger}
        type="button"
        name={name}
        className="gs-dd-btn"
        disabled={disabled}
        data-value={value ?? 'auto'}
        aria-label={ariaLabel}
        aria-haspopup="dialog"
        aria-expanded={open}
        onClick={() => (open ? close() : setOpen(true))}
      >
        {value === null ? (
          <span className="gs-dd-value">{autoLabel}</span>
        ) : (
          <span className="color-dd-bar" style={{ background: `#${value}` }} />
        )}
        <span className="gs-dd-caret" aria-hidden="true">
          <svg width="11" height="11" viewBox="0 0 24 24" fill="none">
            <path
              d="M5.5 9.25 12 15.75l6.5-6.5"
              stroke="currentColor"
              strokeWidth="2.6"
              strokeLinecap="round"
              strokeLinejoin="round"
            />
          </svg>
        </span>
      </button>
      {open && (
        // data-rb-panel: a press in the palette counts as inside for the ribbon's dismissal
        <div
          data-rb-panel=""
          style={{ display: 'contents' }}
          // a press between the swatches must not take the focus out of the list
          onMouseDown={(e) => {
            if (!(e.target instanceof HTMLInputElement)) e.preventDefault()
          }}
        >
          <ColorPicker
            className={paletteClassName}
            value={value ? `#${value}` : null}
            strings={{ ...strings, auto: autoLabel }}
            onPick={(hex, theme) => {
              const picked = hex ? hex.slice(1) : null
              if (theme) onPick(picked, theme)
              else onPick(picked)
              close()
              trigger.current?.focus()
            }}
            moreInputProps={{
              onClick: () => {
                choosing.current = true
              },
              // the system panel reports every colour it passes: the palette stays for the next one
              onChange: (e) => onPick(e.currentTarget.value.slice(1).toUpperCase()),
            }}
          />
        </div>
      )}
    </span>
  )
}
