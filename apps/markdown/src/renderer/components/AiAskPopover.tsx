/**
 * Floating "Ask AI" entry on a text selection, plus the anchored popover that
 * captures one instruction — sent immediately (a normal selection-scoped run)
 * or queued as an anchored edit. Clicking a queued anchor in the document
 * re-opens the same popover in edit mode. (Docs parity; markdown selection
 * kinds add code blocks and task lists.)
 *
 * Mounted at the app root with fixed positioning; ProseMirror's coordsAtPos
 * already speaks viewport coordinates. Positions refresh while the document
 * scrolls. An outside click only closes a new note and keeps its text for the
 * next time; an edit to a queued one is saved.
 */
import { useCallback, useEffect, useLayoutEffect, useRef, useState } from 'react'
import type { ReactElement } from 'react'
import {
  AiAskBox,
  IconAiSpark,
  useAiPanelPrefs,
  type AiAskAnchor,
  type AiAskIconName,
} from '@genoffice/ui'
import type { Editor } from '@tiptap/core'
import { NodeSelection } from '@tiptap/pm/state'
import { CellSelection } from '@tiptap/pm/tables'
import { useI18n, type StringKey } from '../i18n/locale'
import { AI_QUEUE_ANCHOR_CLICK, queueAnchorRange } from '../editor/aiQueueAnchors'
import { setInactiveSelectionShown } from '../editor/inactiveSelection'
import { EDIT_INSTRUCTION_MAX, EDIT_QUEUE_MAX, type EditQueueItem } from '../ai/edit-queue'

interface Props {
  editor: Editor
  queueFull: boolean
  getItem: (qid: string) => EditQueueItem | undefined
  /** run the instruction right away as a normal selection-scoped request */
  onSendNow: (text: string) => void
  /** anchor the current selection and append to the queue */
  onQueueAdd: (text: string) => void
  onQueueUpdate: (qid: string, text: string) => void
  onQueueRemove: (qid: string) => void
}

type OpenState = { mode: 'new' } | { mode: 'edit'; qid: string }

type SelectionKind = 'image' | 'table' | 'code' | 'task' | 'text'

interface QuickAction {
  icon: AiAskIconName
  /** the instruction the AI gets */
  prompt: StringKey
  /** what the menu says, where the instruction is too long for it */
  label?: StringKey
  /** needs the user's own words: goes into the field instead of running */
  fill?: boolean
}

const POLISH: QuickAction = { icon: 'polish', prompt: 'aiChipPolish', label: 'aiAskPolish' }
const GRAMMAR: QuickAction = { icon: 'grammar', prompt: 'aiChipFixGrammar' }

/** Suggestions match what the AI can actually do to the selected element */
const ACTIONS: Record<SelectionKind, QuickAction[]> = {
  image: [
    { icon: 'image', prompt: 'aiChipReplaceImage', fill: true },
    { icon: 'regenerate', prompt: 'aiChipRegenImage' },
    { icon: 'caption', prompt: 'aiChipImageCaption' },
  ],
  table: [{ icon: 'table', prompt: 'aiChipTableEdit', fill: true }, POLISH, GRAMMAR],
  code: [
    { icon: 'explain', prompt: 'aiChipExplainCode', label: 'aiAskExplainCode' },
    { icon: 'fixCode', prompt: 'aiChipFixCode', label: 'aiAskFixCode' },
    { icon: 'comment', prompt: 'aiChipCommentCode', label: 'aiAskCommentCode' },
  ],
  task: [
    { icon: 'split', prompt: 'aiChipSplitTasks', label: 'aiAskSplitTasks' },
    { icon: 'prioritize', prompt: 'aiChipPrioritizeTasks', label: 'aiAskPrioritizeTasks' },
    POLISH,
  ],
  text: [
    POLISH,
    { icon: 'shorten', prompt: 'aiChipShorten', label: 'aiAskShorten' },
    { icon: 'expand', prompt: 'aiChipExpand', label: 'aiAskExpand' },
    GRAMMAR,
  ],
}

function selectionKind(editor: Editor): SelectionKind {
  const sel = editor.state.selection
  if (sel instanceof CellSelection) return 'table'
  if (sel instanceof NodeSelection) {
    if (sel.node.type.name === 'image') return 'image'
    if (sel.node.type.name === 'table') return 'table'
  }
  const { $from } = sel
  for (let depth = $from.depth; depth > 0; depth--) {
    const name = $from.node(depth).type.name
    if (name === 'codeBlock') return 'code'
    if (name === 'taskItem') return 'task'
    if (name === 'table') return 'table'
  }
  return 'text'
}

/** viewport rect of a PM position range */
function rangeRect(editor: Editor, from: number, to: number): AiAskAnchor | null {
  try {
    const a = editor.view.coordsAtPos(from)
    const b = editor.view.coordsAtPos(to)
    return {
      left: Math.min(a.left, b.left),
      top: Math.min(a.top, b.top),
      right: Math.max(a.right, b.right),
      bottom: Math.max(a.bottom, b.bottom),
    }
  } catch {
    return null // positions can be transiently unmappable mid-transaction
  }
}

/** the selected paragraph runs from right to left */
function isRtlAt(editor: Editor): boolean {
  try {
    const { node } = editor.view.domAtPos(editor.state.selection.from)
    const el = node instanceof Element ? node : node.parentElement
    return !!el && getComputedStyle(el).direction === 'rtl'
  } catch {
    return false
  }
}

export function AiAskPopover({
  editor,
  queueFull,
  getItem,
  onSendNow,
  onQueueAdd,
  onQueueUpdate,
  onQueueRemove,
}: Props): ReactElement | null {
  const { t } = useI18n()
  const showAskTrigger = useAiPanelPrefs().showAiAskTrigger
  const [trigger, setTrigger] = useState<{ left: number; top: number } | null>(null)
  const [open, setOpen] = useState<OpenState | null>(null)
  const [kind, setKind] = useState<SelectionKind>('text')
  const [rect, setRect] = useState<AiAskAnchor | null>(null)

  const openRef = useRef(open)
  openRef.current = open
  /** a new note left unsent, back in the field the next time */
  const draftRef = useRef('')

  const anchorRect = useCallback((): AiAskAnchor | null => {
    const state = openRef.current
    if (!state) return null
    if (state.mode === 'edit') {
      const range = queueAnchorRange(editor.state, state.qid)
      return range ? rangeRect(editor, range.from, range.to) : null
    }
    const { from, to, empty } = editor.state.selection
    return empty ? null : rangeRect(editor, from, to)
  }, [editor])

  // floating trigger follows the live selection while the editor is focused
  useEffect(() => {
    const update = () => {
      if (!showAskTrigger) {
        setTrigger(null)
        return
      }
      if (openRef.current) {
        setTrigger(null)
        return
      }
      const { empty, to } = editor.state.selection
      if (empty || !editor.isFocused) {
        setTrigger(null)
        return
      }
      const c = rangeRect(editor, to, to)
      if (!c) {
        setTrigger(null)
        return
      }
      setTrigger({ left: c.right + 6, top: c.bottom + 4 })
    }
    const hide = () => setTrigger(null)
    editor.on('selectionUpdate', update)
    editor.on('focus', update)
    editor.on('blur', hide)
    const scroller = document.querySelector('.editor-scroll')
    scroller?.addEventListener('scroll', update, { passive: true })
    window.addEventListener('resize', update)
    update()
    return () => {
      editor.off('selectionUpdate', update)
      editor.off('focus', update)
      editor.off('blur', hide)
      scroller?.removeEventListener('scroll', update)
      window.removeEventListener('resize', update)
    }
  }, [editor, showAskTrigger])

  // clicking a queued anchor in the document re-opens the popover on that item
  useEffect(() => {
    const onAnchorClick = (e: Event) => {
      const qid = (e as CustomEvent<{ qid: string }>).detail?.qid
      const item = qid ? getItem(qid) : undefined
      if (!item) return
      setOpen({ mode: 'edit', qid: item.qid })
      setTrigger(null)
    }
    window.addEventListener(AI_QUEUE_ANCHOR_CLICK, onAnchorClick)
    return () => window.removeEventListener(AI_QUEUE_ANCHOR_CLICK, onAnchorClick)
  }, [getItem])

  // popover position follows scroll/resize; a vanished anchor closes it
  useLayoutEffect(() => {
    if (!open) return
    const update = () => setRect(anchorRect())
    update()
    const scroller = document.querySelector('.editor-scroll')
    scroller?.addEventListener('scroll', update, { passive: true })
    window.addEventListener('resize', update)
    return () => {
      scroller?.removeEventListener('scroll', update)
      window.removeEventListener('resize', update)
    }
  }, [open, anchorRect])

  const close = useCallback(() => {
    setOpen(null)
    setInactiveSelectionShown(editor, false)
  }, [editor])

  // switching the chip off dismisses a popover it opened; an edit of a queued anchor stays
  useEffect(() => {
    if (!showAskTrigger && openRef.current?.mode === 'new') close()
  }, [showAskTrigger, close])

  // the input takes the DOM selection with it: keep the targeted range visible while the popover is open
  const openFromSelection = () => {
    setKind(selectionKind(editor))
    setOpen({ mode: 'new' })
    setTrigger(null)
    setInactiveSelectionShown(editor, true)
  }

  const editItem = open?.mode === 'edit' ? getItem(open.qid) : undefined

  return (
    <>
      {trigger && !open && showAskTrigger && (
        <button
          className="ai-ask-trigger"
          style={{ left: trigger.left, top: trigger.top }}
          // keep the editor focused and the selection alive
          onMouseDown={(e) => e.preventDefault()}
          onClick={openFromSelection}
        >
          <IconAiSpark />
          {t('aiAskBtn')}
        </button>
      )}
      {open && (
        <AiAskBox
          key={open.mode === 'edit' ? open.qid : 'new'}
          anchor={rect}
          rtl={isRtlAt(editor)}
          label={t(open.mode === 'edit' ? 'aiAskEditTitle' : 'aiAskTitle')}
          placeholder={t('aiAskPlaceholder')}
          sendLabel={t('aiAskSendNow')}
          maxLength={EDIT_INSTRUCTION_MAX}
          initialText={open.mode === 'edit' ? editItem?.instruction : draftRef.current}
          actions={ACTIONS[kind].map(({ icon, prompt, label, fill }) => ({
            icon,
            prompt: t(prompt),
            label: t(label ?? prompt),
            fill,
          }))}
          onDraft={(text) => {
            draftRef.current = text
          }}
          onSend={(text) => {
            onSendNow(text)
            close()
          }}
          queue={{
            label: t('aiAskQueue'),
            fullTip: queueFull ? t('aiQueueFullNotice', { max: EDIT_QUEUE_MAX }) : undefined,
            onAdd: (text) => {
              onQueueAdd(text)
              close()
            },
          }}
          edit={
            open.mode === 'edit'
              ? {
                  deleteLabel: t('blockDelete'),
                  updateLabel: t('aiAskUpdate'),
                  onDelete: () => {
                    onQueueRemove(open.qid)
                    close()
                  },
                  onUpdate: (text) => {
                    onQueueUpdate(open.qid, text)
                    close()
                  },
                }
              : undefined
          }
          onClose={close}
        />
      )}
    </>
  )
}
