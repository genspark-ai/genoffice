import { useCallback, useEffect, useLayoutEffect, useRef, useState } from 'react'
import type { SmartArtEdit } from '../../shared/ipc'
import { useI18n } from '../i18n/locale'
import {
  outlineLines,
  queuedEdit,
  samePath,
  type DiagramNode,
  type SmartArtPick,
} from '../smartart-design'

/** An item on its one line of the pane: its paragraphs run together */
const onOneLine = (text: string): string =>
  text.includes('\n') ? text.replace(/\s*\n\s*/g, ' ').trimEnd() : text

const PANE_WIDTH = 240
const TYPING_PAUSE_MS = 250

interface Props {
  node: DiagramNode
  pick: SmartArtPick | null
  /** the diagram's frame on screen, to sit beside */
  frameRect: () => DOMRect | null
  onPick: (path: number[] | null) => void
  /** run one edit on the diagram; resolves to where the item acted on is afterwards */
  edit: (edit: SmartArtEdit) => Promise<{ node?: number[] } | null>
  /**
   * The item to put the caret in, asked for once from outside (a double-click on its shape)
   * of the pane whose `queueKey` is `key`. A pane nobody asked puts the caret nowhere.
   */
  focusRequest: { key: string; path: number[] } | null
  onFocusHandled: () => void
  /** names the diagram's queue of edits: the same for every pane of the same diagram */
  queueKey: string
  onClose: () => void
}

/**
 * The Text Pane of a diagram: its items as an outline, edited in place. Enter adds an item,
 * Tab and Shift+Tab demote and promote, Backspace in an empty item removes it.
 */
export function SmartArtTextPane({
  node,
  pick,
  frameRect,
  onPick,
  edit,
  focusRequest,
  onFocusHandled,
  queueKey,
  onClose,
}: Props) {
  const { t } = useI18n()
  const lines = outlineLines(node.smartArt.items, node.smartArt.ids)
  const inputs = useRef<Array<HTMLInputElement | null>>([])
  const [draft, setDraft] = useState<{ line: number; id?: string; text: string } | null>(null)
  const draftRef = useRef(draft)
  draftRef.current = draft
  const linesRef = useRef(lines)
  linesRef.current = lines
  const editRef = useRef(edit)
  editRef.current = edit
  const timer = useRef<ReturnType<typeof setTimeout> | null>(null)
  const wantFocus = useRef<number[] | null>(null)
  const [pos, setPos] = useState<{ left: number; top: number } | null>(null)

  const place = useCallback(() => {
    const r = frameRect()
    if (!r) return
    const left = Math.max(8, r.left - PANE_WIDTH - 8)
    const top = Math.max(8, Math.min(r.top, window.innerHeight - 160))
    setPos((prev) => (prev && prev.left === left && prev.top === top ? prev : { left, top }))
  }, [frameRect])
  useLayoutEffect(place)
  useEffect(() => {
    window.addEventListener('resize', place)
    window.addEventListener('scroll', place, true)
    return () => {
      window.removeEventListener('resize', place)
      window.removeEventListener('scroll', place, true)
    }
  }, [place])

  // edits run one after another, in a queue that outlives the pane
  const run = (next: () => Promise<unknown>): Promise<unknown> => queuedEdit(queueKey, next)
  /**
   * Send what was typed, if it differs from the item's text. The item is named by its id,
   * so text typed into one item cannot land on another that has taken its place meanwhile.
   */
  const send = (typed: NonNullable<typeof draft>): Promise<unknown> =>
    run(async () => {
      const now = linesRef.current
      const line = typed.id ? now.find((l) => l.id === typed.id) : now[typed.line]
      if (!line || line.text === typed.text || onOneLine(line.text) === typed.text) return
      await editRef.current({
        kind: 'node',
        action: 'setText',
        node: line.path,
        ...(typed.id ? { id: typed.id } : {}),
        text: typed.text,
      })
    })
  const flush = (): Promise<unknown> => {
    if (timer.current) clearTimeout(timer.current)
    timer.current = null
    const typed = draftRef.current
    return typed ? send(typed) : run(async () => {})
  }
  // a pane that goes while text is still waiting to be sent sends it, after what is in flight
  useEffect(
    () => () => {
      if (timer.current) clearTimeout(timer.current)
      const typed = draftRef.current
      const last = typed && linesRef.current
      const was = typed && (typed.id ? last!.find((l) => l.id === typed.id) : last![typed.line])
      // nothing is sent for text the item already has
      if (!typed || !was || was.text === typed.text || onOneLine(was.text) === typed.text) return
      // the pane's own lines are gone with it: the edit is addressed by the item's id alone
      void queuedEdit(queueKey, () =>
        editRef.current({
          kind: 'node',
          action: 'setText',
          node: was.path,
          ...(typed.id ? { id: typed.id } : {}),
          text: typed.text,
        }),
      )
    },
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [],
  )

  const focusLine = (index: number): void => {
    const el = inputs.current[index]
    if (!el) return
    el.focus()
    el.setSelectionRange(el.value.length, el.value.length)
  }
  // after an edit that moved or added an item, the caret follows it
  const shape = lines.map((l) => l.path.join('.')).join(' ')
  useEffect(() => {
    const want = wantFocus.current
    if (!want) return
    const index = linesRef.current.findIndex((l) => samePath(l.path, want))
    if (index < 0) return
    wantFocus.current = null
    setDraft(null)
    focusLine(index)
  }, [shape])
  const handled = useRef(onFocusHandled)
  handled.current = onFocusHandled
  useEffect(() => {
    if (focusRequest?.key !== queueKey) return
    const index = linesRef.current.findIndex((l) => samePath(l.path, focusRequest.path))
    focusLine(Math.max(index, 0))
    handled.current()
  }, [focusRequest, queueKey])

  const act = (index: number, action: 'addAfter' | 'promote' | 'demote' | 'delete'): void => {
    // the items of a layout this app cannot lay out stay as they are: Enter goes to the next
    if (node.smartArt.textOnly) {
      if (action === 'addAfter') focusLine(Math.min(index + 1, lines.length - 1))
      return
    }
    void flush().then(() =>
      run(async () => {
        const line = linesRef.current[index]
        if (!line) return
        // an item before the one removed keeps its place
        const before = linesRef.current[index - 1]?.path ?? [0]
        const r = await editRef.current({
          kind: 'node',
          action,
          node: line.path,
          ...(line.id ? { id: line.id } : {}),
          ...(action === 'delete' ? { keepChildren: true } : {}),
        })
        if (!r) return
        setDraft(null)
        wantFocus.current = action === 'delete' ? before : (r.node ?? null)
      }),
    )
  }

  return (
    <div
      className="smartart-pane"
      role="group"
      aria-label={t('appSmartArtTextTitle')}
      style={{ left: pos?.left ?? 8, top: pos?.top ?? 8, width: PANE_WIDTH }}
      onMouseDown={(e) => e.stopPropagation()}
    >
      <div className="smartart-pane-head">
        <span>{t('appSmartArtTextTitle')}</span>
        <button
          className="smartart-pane-close"
          aria-label={t('paneCsdClose')}
          onClick={() => void flush().then(onClose)}
        >
          ×
        </button>
      </div>
      <div className="smartart-pane-lines">
        {lines.map((line, i) => (
          <div
            key={i}
            className={`smartart-pane-line${pick && samePath(pick.path, line.path) ? ' picked' : ''}`}
            style={{ paddingInlineStart: 8 + line.level * 16 }}
            data-level={line.level}
          >
            <span className="smartart-pane-bullet" aria-hidden="true">
              •
            </span>
            <input
              ref={(el) => {
                inputs.current[i] = el
              }}
              value={draft?.line === i ? draft.text : onOneLine(line.text)}
              placeholder={t('ribbonSmartArtTextPlaceholder')}
              aria-label={t('ribbonSmartArtTextEntry', { n: i + 1 })}
              spellCheck={false}
              onFocus={() => onPick(line.path)}
              onBlur={() => {
                void flush().then(() => {
                  if (draftRef.current?.line === i) setDraft(null)
                })
              }}
              onChange={(e) => {
                setDraft({ line: i, ...(line.id ? { id: line.id } : {}), text: e.target.value })
                if (timer.current) clearTimeout(timer.current)
                if ((e.nativeEvent as InputEvent).isComposing) return
                timer.current = setTimeout(() => void flush(), TYPING_PAUSE_MS)
              }}
              onCompositionEnd={() => {
                if (timer.current) clearTimeout(timer.current)
                timer.current = setTimeout(() => void flush(), TYPING_PAUSE_MS)
              }}
              onKeyDown={(e) => {
                if (e.nativeEvent.isComposing || e.metaKey || e.ctrlKey || e.altKey) return
                const handled = (): void => {
                  e.preventDefault()
                  e.stopPropagation()
                }
                if (e.key === 'Enter') {
                  handled()
                  act(i, 'addAfter')
                } else if (e.key === 'Tab') {
                  handled()
                  act(i, e.shiftKey ? 'promote' : 'demote')
                } else if (e.key === 'Backspace' && e.currentTarget.value === '') {
                  handled()
                  if (lines.length > 1) act(i, 'delete')
                } else if (e.key === 'ArrowUp' && i > 0) {
                  handled()
                  focusLine(i - 1)
                } else if (e.key === 'ArrowDown' && i < lines.length - 1) {
                  handled()
                  focusLine(i + 1)
                }
              }}
            />
          </div>
        ))}
      </div>
    </div>
  )
}
