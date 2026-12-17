import React from 'react'
import './ai-stream.css'

/**
 * Roll-back action in a reply's footer: puts the document back to what it was before the
 * run's first edit. Drawn after the reply's icon actions, with a label because it acts on
 * the document rather than on the reply; each editor passes its own wording.
 *
 * The glyph is a clock wound back, not the toolbar's undo arrow: undo steps back one edit,
 * this returns to a point in time. Once the run was rolled back the same place offers the
 * way forward again (`reapply`): the clock wound the other way, and the label says so.
 */
export function AiRollbackButton({
  label,
  disabled,
  reapply = false,
  onClick,
}: {
  readonly label: string
  readonly disabled: boolean
  /** the action puts the rolled-back edits back instead of taking them out */
  readonly reapply?: boolean
  readonly onClick: () => void
}): React.JSX.Element {
  return (
    <button type="button" className="ai-rollback-btn" disabled={disabled} onClick={onClick}>
      {/* 24-canvas glyph at 18px, the row's icon box: stroke 1.5 paints 1.125px, the copy glyph's line weight */}
      <svg
        width="18"
        height="18"
        viewBox="0 0 24 24"
        fill="none"
        stroke="currentColor"
        strokeWidth="1.5"
        strokeLinecap="round"
        strokeLinejoin="round"
        aria-hidden
      >
        {/* the dial, open at the upper corner where it runs into the arrowhead; mirrored to wind forward */}
        <g transform={reapply ? 'matrix(-1 0 0 1 24 0)' : undefined}>
          <path d="M3.75 12a8.25 8.25 0 1 0 2.42-5.83L3.75 8.5" />
          <path d="M3.75 4v4.5h4.5" />
        </g>
        <path d="M12 7.5V12l3 1.75" />
      </svg>
      <span className="ai-rollback-label">{label}</span>
    </button>
  )
}

/**
 * What the action's place says once the run was rolled back and nothing can be done about it
 * from here: a later run taken back along with the one the roll-back started from, or any
 * rolled-back run after the document changed again. A quiet line, so the place holds either
 * an action or this, never both.
 */
export function AiRolledBackNote({ label }: { readonly label: string }): React.JSX.Element {
  return (
    <span className="ai-rolled-back">
      <svg
        width="14"
        height="14"
        viewBox="0 0 24 24"
        fill="none"
        stroke="currentColor"
        strokeWidth="2"
        strokeLinecap="round"
        strokeLinejoin="round"
        aria-hidden
      >
        <path d="M5 12.5l4.5 4.5L19 7.5" />
      </svg>
      <span className="ai-rollback-label">{label}</span>
    </span>
  )
}
