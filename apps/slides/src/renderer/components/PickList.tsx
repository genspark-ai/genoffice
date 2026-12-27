import { useEffect, useRef, type KeyboardEvent } from 'react'

/** Enter in a field confirms its dialog. The key goes no further: the opener has the focus by then. */
export const onEnter = (submit: () => void) => (e: KeyboardEvent) => {
  if (e.key !== 'Enter' || e.nativeEvent.isComposing) return
  if (!(e.target instanceof HTMLInputElement)) return
  e.preventDefault()
  submit()
}

/** A visible list box: the arrow keys move the choice, Enter or a double-click confirms it. */
export function PickList({
  label,
  items,
  picked,
  autoFocus,
  onPick,
  onSubmit,
}: {
  label: string
  items: readonly string[]
  /** -1: nothing is chosen yet */
  picked: number
  autoFocus?: boolean
  onPick: (index: number) => void
  onSubmit: (index: number) => void
}) {
  const list = useRef<HTMLDivElement>(null)
  const first = useRef(picked)
  useEffect(() => {
    list.current?.children[first.current]?.scrollIntoView?.({ block: 'nearest' })
  }, [])
  const stop = Math.max(picked, 0)
  const onKeyDown = (e: KeyboardEvent<HTMLDivElement>) => {
    const to = {
      ArrowDown: Math.min(picked + 1, items.length - 1),
      ArrowUp: Math.max(picked - 1, 0),
      Home: 0,
      End: items.length - 1,
    }[e.key]
    if (to !== undefined) {
      e.preventDefault()
      onPick(to)
      ;(e.currentTarget.children[to] as HTMLElement | undefined)?.focus()
    } else if (e.key === 'Enter' && items.length > 0) {
      e.preventDefault()
      onSubmit(picked)
    }
  }
  return (
    <div ref={list} className="dlg-list" role="listbox" aria-label={label} onKeyDown={onKeyDown}>
      {items.map((text, i) => (
        <button
          key={i}
          type="button"
          role="option"
          aria-selected={i === picked}
          className={i === picked ? 'active' : undefined}
          tabIndex={i === stop ? 0 : -1}
          autoFocus={autoFocus && i === stop}
          onClick={() => onPick(i)}
          onDoubleClick={() => onSubmit(i)}
        >
          {text}
        </button>
      ))}
    </div>
  )
}
