import { useEffect, useId, useRef } from 'react'

/// Excel's three-part column in Format Cells > Font: the label, what is chosen
/// now, and the list to choose from. The list is one tab stop; arrows, Home,
/// End and typing a first letter move in it.
export function PickColumn({
  label,
  value,
  options,
  onPick,
}: {
  readonly label: string
  readonly value: string
  readonly options: readonly { readonly value: string; readonly label: string }[]
  readonly onPick: (value: string) => void
}): React.JSX.Element {
  const id = useId()
  const list = useRef<HTMLDivElement>(null)
  const current = options.findIndex((option) => option.value === value)
  useEffect(() => {
    list.current?.children[current]?.scrollIntoView?.({ block: 'nearest' })
  }, [current])

  const move = (event: React.KeyboardEvent): void => {
    const last = options.length - 1
    let next = -1
    if (event.key === 'ArrowDown') next = Math.min(last, current + 1)
    else if (event.key === 'ArrowUp') next = Math.max(0, current - 1)
    else if (event.key === 'Home') next = 0
    else if (event.key === 'End') next = last
    else if (event.key.length === 1 && !event.metaKey && !event.ctrlKey && !event.altKey) {
      const letter = event.key.toLowerCase()
      const from = [...options.keys()].map((step) => (current + 1 + step) % options.length)
      next = from.find((at) => options[at]!.label.toLowerCase().startsWith(letter)) ?? -1
    }
    const option = options[next]
    if (!option) return
    event.preventDefault()
    onPick(option.value)
  }

  return (
    <div className="dlg-above">
      <span className="dlg-label" id={id}>
        {label}
      </span>
      <output className="dlg-input fc-current">{options[current]?.label ?? value}</output>
      <div
        ref={list}
        className="dlg-list fc-options"
        role="listbox"
        tabIndex={0}
        aria-labelledby={id}
        aria-activedescendant={current < 0 ? undefined : `${id}-${current}`}
        onKeyDown={move}
      >
        {options.map((option, index) => (
          <button
            key={option.value}
            id={`${id}-${index}`}
            type="button"
            role="option"
            tabIndex={-1}
            aria-selected={index === current}
            className={index === current ? 'active' : undefined}
            // the list keeps the focus
            onMouseDown={(event) => {
              event.preventDefault()
              list.current?.focus()
            }}
            onClick={() => onPick(option.value)}
          >
            {option.label}
          </button>
        ))}
      </div>
    </div>
  )
}
