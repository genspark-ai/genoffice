/**
 * The text of one SmartArt item, edited where it stands on the canvas. Enter is another
 * paragraph of the item, Tab and Shift+Tab a tab, as in PowerPoint: the item's level changes
 * from the Text Pane and the ribbon only. A click elsewhere keeps the text, Esc gives it up.
 * Coordinates are the stage's CSS px.
 */
import React, { useEffect, useRef, useState } from 'react'

import type { SmartArtInlinePlace } from '../smartart-design'

export type SmartArtInlineTarget = SmartArtInlinePlace

export function SmartArtInlineEdit({
  target,
  onCommit,
  onCancel,
}: {
  target: SmartArtInlineTarget
  onCommit: (text: string) => void
  onCancel: () => void
}) {
  const ref = useRef<HTMLTextAreaElement>(null)
  const done = useRef(false)
  const [rows, setRows] = useState(() => target.text.split('\n').length)
  useEffect(() => {
    const el = ref.current
    if (!el) return
    el.focus()
    el.select()
  }, [])
  const finish = (keep: boolean): void => {
    if (done.current) return
    done.current = true
    if (keep) onCommit(typed())
    else onCancel()
  }
  const typed = (): string => {
    const text = ref.current?.value ?? target.text
    // only line breaks typed: the item is still empty and keeps its prompt
    return /^\n*$/.test(text) ? '' : text
  }
  const { x, y, w } = target.box
  const lineHeight = target.fontSize * 1.2
  // the paragraph's own box grows with the lines typed into it
  const h = target.align ? Math.max(target.box.h, rows * lineHeight) : target.box.h
  return (
    <textarea
      ref={ref}
      className="smartart-inline-edit"
      data-smartart-inline={target.path.join('.')}
      data-smartart-source={target.sourceId}
      defaultValue={target.text}
      spellCheck={false}
      style={{
        left: x,
        top: y,
        width: w,
        height: h,
        fontSize: target.fontSize,
        ...(target.align ? { textAlign: target.align } : {}),
        // a box that is the shape centres its lines as the drawn text does; one that is
        // the paragraph already starts where the text does
        paddingTop: target.align ? 0 : Math.max(2, (h - rows * lineHeight) / 2),
        ...(target.align ? { paddingBottom: 0 } : {}),
      }}
      onMouseDown={(e) => e.stopPropagation()}
      onBlur={() => finish(true)}
      onInput={(e) => setRows(e.currentTarget.value.split('\n').length)}
      onKeyDown={(e) => {
        // the keys that start a show go on to the window, which keeps this text first
        if (e.key !== 'F5' && !(e.key === 'Enter' && e.metaKey)) e.stopPropagation()
        if (e.key === 'Escape') {
          e.preventDefault()
          finish(false)
        } else if (
          e.key === 'Tab' &&
          !e.metaKey &&
          !e.ctrlKey &&
          !e.altKey &&
          !e.nativeEvent.isComposing
        ) {
          e.preventDefault()
          const el = e.currentTarget
          el.setRangeText('\t', el.selectionStart, el.selectionEnd, 'end')
        }
      }}
    />
  )
}
