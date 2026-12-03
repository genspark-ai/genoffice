/**
 * Speaker notes that hold an equation: the text is edited in place as plain text, and
 * each equation stands in it as one thing drawn as an equation. What is stored is the
 * same plain text a text box would give (an equation is its reading), so the notes are
 * saved exactly as when they are typed in a plain box.
 */
import React, { useEffect, useRef } from 'react'
import { notesSegments, type NotesMath } from '../../shared/notes-math'
import { notesBoxText } from '../notes-math'

function fill(box: HTMLElement, text: string, maths: readonly NotesMath[]): void {
  box.replaceChildren()
  notesSegments(text, maths).forEach((line, i) => {
    if (i > 0) box.append('\n')
    for (const seg of line) {
      if (typeof seg === 'string') {
        if (seg) box.append(seg)
        continue
      }
      const eq = document.createElement('span')
      eq.className = 'notes-eq'
      eq.contentEditable = 'false'
      eq.dataset.reading = seg.reading
      eq.innerHTML = seg.mathml
      box.append(eq)
    }
  })
  if (text.endsWith('\n')) box.append('\n')
}

export function NotesText({
  text,
  maths,
  className,
  style,
  placeholder,
  label,
  readOnly,
  onChange,
  onBlur,
}: {
  text: string
  maths: readonly NotesMath[]
  className?: string
  style?: React.CSSProperties
  placeholder?: string
  label?: string
  readOnly?: boolean
  onChange?: (text: string) => void
  onBlur?: () => void
}) {
  const ref = useRef<HTMLDivElement>(null)
  // the box is only filled again when what it should hold is not what it holds: typing keeps its caret
  useEffect(() => {
    const box = ref.current
    if (!box) return
    const drawn = box.querySelectorAll('.notes-eq').length
    const due = notesSegments(text, maths)
      .flat()
      .filter((s) => typeof s !== 'string').length
    if (notesBoxText(box) !== text || drawn !== due) fill(box, text, maths)
  }, [text, maths])
  return (
    <div
      ref={ref}
      className={`notes-rich${className ? ` ${className}` : ''}`}
      style={style}
      role="textbox"
      aria-multiline="true"
      aria-label={label}
      data-placeholder={placeholder}
      contentEditable={readOnly ? false : 'plaintext-only'}
      suppressContentEditableWarning
      spellCheck={false}
      onInput={(e) => onChange?.(notesBoxText(e.currentTarget))}
      onBlur={onBlur}
    />
  )
}
