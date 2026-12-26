/**
 * The anchored "Ask AI" popover every editor shows on a selection: a field to
 * type a request in over a menu of quick actions. The editor supplies the
 * anchor and what each choice does; it keeps the draft, so that it can drop it
 * when another document opens.
 */
import { useCallback, useEffect, useLayoutEffect, useRef, useState } from 'react'
import { AiAskIcon, type AiAskIconName } from './ai-ask-icons'
import { IconComposerEnter } from './icons'
import { useImeEnterGuard } from './ime-enter'
import { trapTab } from './modal-keys'

/** Viewport rect of what the request is about */
export interface AiAskAnchor {
  left: number
  top: number
  right: number
  bottom: number
}

export interface AiAskAction {
  icon: AiAskIconName
  label: string
  /** the instruction the AI gets */
  prompt: string
  /** needs the user's own words: goes into the field instead of running */
  fill?: boolean | undefined
}

export interface AiAskBoxProps {
  /** null hides the popover while its anchor is out of view; the text stays */
  anchor: AiAskAnchor | null
  /** the anchor starts on its right edge */
  rtl?: boolean | undefined
  /** vertical range to stay inside, where that is less than the window */
  band?: { top: number; bottom: number } | undefined
  /** accessible name; nothing on screen repeats it */
  label: string
  placeholder: string
  sendLabel: string
  maxLength: number
  initialText?: string | undefined
  actions: readonly AiAskAction[]
  onSend: (text: string) => void
  /** what is typed but not sent, reported as it changes; empty once it is used */
  onDraft?: ((text: string) => void) | undefined
  /** only for editors that have a queue; `fullTip` says why it takes no more */
  queue?: { label: string; fullTip?: string | undefined; onAdd: (text: string) => void } | undefined
  /** a queued request being edited: Delete and Update in place of sending */
  edit?:
    | {
        deleteLabel: string
        updateLabel: string
        onDelete: () => void
        onUpdate: (text: string) => void
      }
    | undefined
  /** closed without a choice: Escape, or a press outside */
  onClose: () => void
  /** a press inside a frame reaches this document only as a blur */
  closeOnBlur?: boolean | undefined
}

const WIDTH = 320
const GAP = 8
const EDGE = 8
/** assumed before the first measurement */
const EST_HEIGHT = 190

const FIRST_LETTER = /\p{L}/u
const RTL_LETTER = /[\u0590-\u08ff\ufb1d-\ufdff\ufe70-\ufefc]/

/** Whether the text runs from right to left; without letters the interface decides. */
export function aiAskStartsRtl(text: string | undefined): boolean {
  const letter = text?.match(FIRST_LETTER)?.[0]
  return letter ? RTL_LETTER.test(letter) : document.documentElement.dir === 'rtl'
}

/** Below the anchor, else above, else over its lower end (its top end inside a band). */
export function aiAskPosition(
  anchor: AiAskAnchor,
  height: number,
  view: { width: number; height: number },
  rtl = false,
  band?: { top: number; bottom: number },
): { left: number; top: number } {
  const minTop = Math.max(band?.top ?? 0, EDGE)
  const maxBottom = Math.min(band?.bottom ?? Infinity, view.height - EDGE)
  const lowest = Math.max(minTop, maxBottom - height)
  const below = anchor.bottom + GAP
  const above = anchor.top - GAP - height
  const top =
    below + height <= maxBottom
      ? below
      : above >= minTop
        ? above
        : band
          ? Math.min(Math.max(anchor.top + GAP, minTop), lowest)
          : lowest
  const start = rtl ? anchor.right - WIDTH : anchor.left
  return { left: Math.max(EDGE, Math.min(start, view.width - WIDTH - EDGE)), top }
}

export function AiAskBox({
  anchor,
  rtl,
  band,
  label,
  placeholder,
  sendLabel,
  maxLength,
  initialText = '',
  actions,
  onSend,
  onDraft,
  queue,
  edit,
  onClose,
  closeOnBlur,
}: AiAskBoxProps) {
  const [text, setTextState] = useState(initialText)
  // the tallest it has been: rows that come and go while typing never move the field
  const [height, setHeight] = useState(0)
  const boxRef = useRef<HTMLDivElement>(null)
  const inputRef = useRef<HTMLInputElement>(null)
  const openedRef = useRef(false)
  const ime = useImeEnterGuard()

  const value = text.trim()
  const setText = (next: string) => {
    setTextState(next)
    if (!edit) onDraft?.(next.trim())
  }

  // the field is only there once the popover has its place
  const placed = anchor !== null
  useLayoutEffect(() => {
    const shown = boxRef.current?.offsetHeight ?? 0
    if (shown > height) setHeight(shown)
  }, [height, placed, value])

  useEffect(() => {
    if (!placed) return
    inputRef.current?.focus({ preventScroll: true })
    if (!openedRef.current) inputRef.current?.select()
    openedRef.current = true
  }, [placed])

  /** a press outside keeps what was typed: a new request as the draft, an edit in its queue item */
  const leaveRef = useRef(() => {})
  leaveRef.current = () => {
    if (edit && value) edit.onUpdate(value)
    else onClose()
  }
  const leave = useCallback(() => leaveRef.current(), [])
  useEffect(() => {
    const onPointerDown = (e: PointerEvent) => {
      if (!boxRef.current?.contains(e.target as Node)) leave()
    }
    // capture phase: canvases swallow pointer events
    document.addEventListener('pointerdown', onPointerDown, true)
    if (closeOnBlur) window.addEventListener('blur', leave)
    return () => {
      document.removeEventListener('pointerdown', onPointerDown, true)
      window.removeEventListener('blur', leave)
    }
  }, [closeOnBlur, leave])

  if (!anchor) return null

  const send = (instruction: string) => {
    onDraft?.('')
    onSend(instruction)
  }
  const submit = () => {
    if (!value) return
    if (edit) edit.onUpdate(value)
    else send(value)
  }

  const view = { width: window.innerWidth, height: window.innerHeight }
  const { left, top } = aiAskPosition(anchor, height || EST_HEIGHT, view, rtl, band)

  return (
    <div
      ref={boxRef}
      className="ai-ask-pop"
      style={{ left, top, width: WIDTH }}
      role="dialog"
      aria-label={label}
      onKeyDown={(e) => {
        if (e.key === 'Escape') {
          e.preventDefault()
          e.stopPropagation()
          onClose()
        } else if (e.key === 'Tab') trapTab(boxRef.current, e)
      }}
    >
      <div className="ai-ask-field">
        <input
          ref={inputRef}
          className="ai-ask-pop-input"
          value={text}
          maxLength={maxLength}
          placeholder={placeholder}
          aria-label={placeholder}
          onChange={(e) => setText(e.target.value)}
          onCompositionStart={ime.handleCompositionStart}
          onCompositionEnd={ime.handleCompositionEnd}
          onKeyDown={(e) => {
            if (e.key === 'Enter' && !ime.isImeConfirm(e.nativeEvent)) {
              e.preventDefault()
              submit()
            }
          }}
        />
        {!edit && (
          <button
            type="button"
            className="ai-send-btn"
            disabled={!value}
            data-tip={sendLabel}
            aria-label={sendLabel}
            onClick={submit}
          >
            <IconComposerEnter size={16} />
          </button>
        )}
      </div>
      {edit ? (
        <div className="ai-ask-pop-foot">
          <button type="button" className="ai-ask-cancel" onClick={edit.onDelete}>
            {edit.deleteLabel}
          </button>
          <button type="button" className="ai-ask-confirm" disabled={!value} onClick={submit}>
            {edit.updateLabel}
          </button>
        </div>
      ) : value ? (
        queue && (
          <div className="ai-ask-menu">
            <button
              type="button"
              className="ai-ask-item ai-ask-queue"
              disabled={queue.fullTip !== undefined}
              data-tip={queue.fullTip}
              onClick={() => {
                onDraft?.('')
                queue.onAdd(value)
              }}
            >
              <AiAskIcon name="queue" />
              {queue.label}
            </button>
          </div>
        )
      ) : (
        <div className="ai-ask-menu">
          {actions.map((action) => (
            <button
              key={action.prompt}
              type="button"
              className="ai-ask-item"
              onClick={() => {
                if (!action.fill) return send(action.prompt)
                setText(action.prompt)
                inputRef.current?.focus()
              }}
            >
              <AiAskIcon name={action.icon} />
              {action.label}
            </button>
          ))}
        </div>
      )}
    </div>
  )
}
