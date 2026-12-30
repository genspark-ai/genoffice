import { useEffect, useRef, useState } from 'react'
import type { OutlineRow } from './outline'

type Drop = 'before' | 'after' | 'under'

type Props = {
  rows: readonly OutlineRow[]
  current?: string
  /** the row to put the caret in, once it is there */
  focus?: { id: string }
  label: string
  pick: (id: string) => void
  write: (id: string, text: string) => void
  add: (id: string, sibling: boolean) => void
  level: (id: string, up: boolean) => void
  remove: (id: string, next?: string) => void
  undo: (redo: boolean) => void
  fold: (id: string) => void
  foldLabel: (folded: boolean) => string
  /** the line put before or after another, or under it */
  move: (id: string, to: string, where: Drop) => void
}

/** A mind map as a list: a line per topic, typed in a row with Enter, Tab and Shift+Tab. */
export function OutlinePanel({
  rows,
  current,
  focus,
  label,
  pick,
  write,
  add,
  level,
  remove,
  undo,
  fold,
  foldLabel,
  move,
}: Props) {
  const dragged = useRef<string | undefined>(undefined)
  const [drop, setDrop] = useState<{ id: string; where: Drop }>()
  const list = useRef<HTMLDivElement>(null)
  const field = (id: string) =>
    list.current?.querySelector<HTMLInputElement>(`input[data-row="${CSS.escape(id)}"]`)
  useEffect(() => {
    if (focus) field(focus.id)?.focus()
  }, [focus])
  // a line shows the words of its topic as they change on the board, and keeps its caret
  const shown = useRef(new Map<string, string>())
  useEffect(() => {
    for (const row of rows) {
      if (shown.current.get(row.id) === row.text) continue
      shown.current.set(row.id, row.text)
      const input = field(row.id)
      if (input && input.value !== row.text) input.value = row.text
    }
  })
  return (
    <div className="outline" role="tree" aria-label={label} ref={list}>
      {rows.map((row, at) => {
        const kept = (input: HTMLInputElement) => {
          if (input.value !== row.text) write(row.id, input.value)
        }
        // the line beside this one under the same topic, the way `by` goes
        const beside = (by: 1 | -1) => {
          for (let next = at + by; rows[next] && rows[next].depth >= row.depth; next += by)
            if (rows[next].depth === row.depth) return rows[next]
        }
        return (
          <div
            className="outline-row"
            role="treeitem"
            aria-level={row.depth + 1}
            aria-selected={row.id === current}
            key={row.id}
            data-drop={drop?.id === row.id ? drop.where : undefined}
            style={{ paddingInlineStart: 6 + row.depth * 14 }}
            onDragOver={(event) => {
              if (!dragged.current || dragged.current === row.id) return
              event.preventDefault()
              const box = event.currentTarget.getBoundingClientRect()
              const part = (event.clientY - box.top) / box.height
              // the central topic has nothing beside it
              const where =
                !row.depth || (part > 0.3 && part < 0.7)
                  ? 'under'
                  : part <= 0.3
                    ? 'before'
                    : 'after'
              if (drop?.id !== row.id || drop.where !== where) setDrop({ id: row.id, where })
            }}
            onDragLeave={() => setDrop((last) => (last?.id === row.id ? undefined : last))}
            onDrop={(event) => {
              event.preventDefault()
              if (dragged.current && drop?.id === row.id) move(dragged.current, row.id, drop.where)
              dragged.current = undefined
              setDrop(undefined)
            }}
          >
            <span
              className="outline-grip"
              draggable={row.depth > 0}
              onDragStart={(event) => {
                dragged.current = row.id
                event.dataTransfer.effectAllowed = 'move'
                event.dataTransfer.setData('text/plain', row.text)
              }}
              onDragEnd={() => {
                dragged.current = undefined
                setDrop(undefined)
              }}
            >
              {row.kids || row.folded ? (
                <button
                  type="button"
                  className="outline-fold"
                  aria-expanded={!row.folded}
                  aria-label={foldLabel(row.folded > 0)}
                  title={foldLabel(row.folded > 0)}
                  onClick={() => fold(row.id)}
                />
              ) : (
                <span className="outline-dot" aria-hidden="true" />
              )}
            </span>
            <input
              data-row={row.id}
              defaultValue={row.text}
              aria-label={row.text || label}
              maxLength={20000}
              onFocus={() => pick(row.id)}
              onBlur={(event) => kept(event.currentTarget)}
              onKeyDown={(event) => {
                if (event.nativeEvent.isComposing) return
                const input = event.currentTarget
                const to = (other?: OutlineRow) => other && field(other.id)?.focus()
                const command = (event.metaKey || event.ctrlKey) && !event.altKey
                const z = event.key.toLowerCase()
                if (event.key === 'Escape' && (input.value !== row.text || event.repeat)) {
                  // what was typed in the line is given up, and the outline stays
                  event.preventDefault()
                  event.stopPropagation()
                  input.value = row.text
                } else if (command && (z === 'z' || z === 'y') && input.value === row.text) {
                  // with nothing typed in the line to take back, the board's last step is
                  event.preventDefault()
                  undo(event.shiftKey || z === 'y')
                } else if (event.key === 'Enter') {
                  event.preventDefault()
                  kept(input)
                  add(row.id, row.depth > 0)
                } else if (event.key === 'Tab') {
                  event.preventDefault()
                  kept(input)
                  level(row.id, event.shiftKey)
                } else if (event.key === 'Backspace' && !input.value && row.depth > 0) {
                  event.preventDefault()
                  remove(row.id, rows[at - 1]?.id)
                } else if (event.altKey && (event.key === 'ArrowUp' || event.key === 'ArrowDown')) {
                  // Alt with an arrow takes the line past the one beside it
                  event.preventDefault()
                  const other = beside(event.key === 'ArrowUp' ? -1 : 1)
                  if (!other) return
                  kept(input)
                  move(row.id, other.id, event.key === 'ArrowUp' ? 'before' : 'after')
                } else if (event.key === 'ArrowUp') {
                  event.preventDefault()
                  to(rows[at - 1])
                } else if (event.key === 'ArrowDown') {
                  event.preventDefault()
                  to(rows[at + 1])
                }
              }}
            />
            {row.folded > 0 && <span className="outline-count">{row.folded}</span>}
          </div>
        )
      })}
    </div>
  )
}
