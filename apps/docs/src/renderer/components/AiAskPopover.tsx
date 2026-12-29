/**
 * Floating "Ask AI" entry on a text selection, plus the anchored popover that
 * captures one instruction — sent immediately (a normal selection-scoped run)
 * or queued as an anchored edit. Clicking a queued anchor in the document
 * re-opens the same popover in edit mode.
 *
 * Mounted at the app root with fixed positioning; ProseMirror's coordsAtPos
 * already speaks viewport coordinates. Positions refresh while the document
 * scrolls. An outside click only closes a new note and keeps its text for the
 * next time; an edit to a queued one is saved.
 */
import React, { useCallback, useEffect, useLayoutEffect, useRef, useState } from 'react'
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
import { AI_QUEUE_ANCHOR_CLICK, queueAnchorRange } from '../editor/ai-queue-anchors'
import { setInactiveSelectionShown } from '../editor/inactive-selection'
import { rotateGripBox } from '../editor/picture-rotate'
import { documentPort, pictureTriggerSpot, selectedPictureBox, spotTaken } from './ask-trigger-spot'
import { EDIT_INSTRUCTION_MAX, EDIT_QUEUE_MAX, type DocsEditQueueItem } from '../ai/edit-queue'

interface Props {
  editor: Editor
  queueFull: boolean
  getItem: (qid: string) => DocsEditQueueItem | undefined
  /** run the instruction right away as a normal selection-scoped request */
  onSendNow: (text: string) => void
  /** anchor the current selection and append to the queue */
  onQueueAdd: (text: string) => void
  onQueueUpdate: (qid: string, text: string) => void
  onQueueRemove: (qid: string) => void
}

type OpenState = { mode: 'new' } | { mode: 'edit'; qid: string }

type SelectionKind = 'image' | 'chart' | 'table' | 'text'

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
  chart: [
    { icon: 'chart', prompt: 'aiChipChartData', fill: true },
    { icon: 'title', prompt: 'aiChipChartTitle', fill: true },
  ],
  table: [{ icon: 'table', prompt: 'aiChipTableEdit', fill: true }, POLISH, GRAMMAR],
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
    if (sel.node.type.name === 'docTable') return 'table'
    if (sel.node.type.name === 'docInlineImage' && !sel.node.attrs.rule) return 'image'
    if (sel.node.type.name === 'docProtected') {
      // native docx charts are passthrough blocks + chartDisplay; AI/UI-created ones are blockType 'chart'
      if (sel.node.attrs.chartDisplay) return 'chart'
      const blockType = sel.node.attrs.blockType as string
      if (blockType === 'image') return 'image'
      if (blockType === 'chart') return 'chart'
      if (blockType === 'table') return 'table'
    }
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

/** the button's width and a gap */
const TRIGGER_ROOM_PX = 96
/** a pagination pass moves the picture after the edit that caused it */
const SETTLE_MS = 180

export function AiAskPopover({
  editor,
  queueFull,
  getItem,
  onSendNow,
  onQueueAdd,
  onQueueUpdate,
  onQueueRemove,
}: Props): React.JSX.Element | null {
  const { t } = useI18n()
  const showAskTrigger = useAiPanelPrefs().showAiAskTrigger
  const [trigger, setTrigger] = useState<{ left: number; top: number } | null>(null)
  const [open, setOpen] = useState<OpenState | null>(null)
  const [kind, setKind] = useState<SelectionKind>('text')
  const [rect, setRect] = useState<AiAskAnchor | null>(null)

  const triggerRef = useRef<HTMLButtonElement>(null)
  /** the button as last measured: its words are as long as the language makes them */
  const triggerSize = useRef({ width: 100, height: 32 })
  const updateTrigger = useRef(() => {})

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
    if (empty) return null
    // from the picture its button is on
    const picture = selectionKind(editor) === 'image' ? selectedPictureBox(editor) : null
    return picture ?? rangeRect(editor, from, to)
  }, [editor])

  // floating trigger follows the live selection while the editor is focused
  useEffect(() => {
    let watched: HTMLElement | null = null
    const watch = (el: HTMLElement | null) => {
      if (el === watched) return
      if (watched) column?.unobserve(watched)
      if (el) column?.observe(el)
      watched = el
    }
    const update = () => {
      if (openRef.current) {
        setTrigger(null)
        return
      }
      if (!showAskTrigger) {
        setTrigger(null)
        return
      }
      const { empty, to } = editor.state.selection
      if (empty || !editor.isFocused) {
        setTrigger(null)
        return
      }
      const picture = selectionKind(editor) === 'image' ? selectedPictureBox(editor) : null
      watch(picture?.el ?? null)
      if (picture) {
        setTrigger(
          pictureTriggerSpot(
            picture,
            triggerSize.current,
            documentPort(),
            picture.turned,
            (spot) => spotTaken(editor, picture.el, spot),
            rotateGripBox(editor.view),
          ),
        )
        return
      }
      const c = rangeRect(editor, to, to)
      if (!c) {
        setTrigger(null)
        return
      }
      const left = c.right + 6
      // beside the Format Picture pane, not over its fields
      const pane = document.querySelector('.picture-format-pane')?.getBoundingClientRect()
      setTrigger({
        left: pane && pane.width > 0 ? Math.min(left, pane.left - TRIGGER_ROOM_PX) : left,
        top: c.bottom + 4,
      })
    }
    updateTrigger.current = update
    const hide = () => setTrigger(null)
    // an edit moves a picture without a new selection
    let frame = 0
    let settle = 0
    const onTransaction = () => {
      if (selectionKind(editor) !== 'image') return
      cancelAnimationFrame(frame)
      frame = requestAnimationFrame(update)
      window.clearTimeout(settle)
      settle = window.setTimeout(update, SETTLE_MS)
    }
    editor.on('selectionUpdate', update)
    editor.on('focus', update)
    editor.on('blur', hide)
    editor.on('transaction', onTransaction)
    const scroller = document.querySelector('.editor-scroll')
    scroller?.addEventListener('scroll', update, { passive: true })
    window.addEventListener('resize', update)
    // a side panel opening or closing moves the page as well
    const column = scroller ? new ResizeObserver(update) : null
    if (scroller) column?.observe(scroller)
    // Recompute on every re-subscribe, in particular when the setting is
    // toggled: turning it off clears a stale position, and turning it back on
    // must not resurrect that position without a fresh selection event.
    update()
    return () => {
      editor.off('selectionUpdate', update)
      editor.off('focus', update)
      editor.off('blur', hide)
      editor.off('transaction', onTransaction)
      cancelAnimationFrame(frame)
      window.clearTimeout(settle)
      scroller?.removeEventListener('scroll', update)
      window.removeEventListener('resize', update)
      column?.disconnect()
    }
  }, [editor, showAskTrigger])

  // a button that turns out larger or smaller than assumed moves to fit its corner
  useLayoutEffect(() => {
    const width = triggerRef.current?.offsetWidth ?? 0
    const height = triggerRef.current?.offsetHeight ?? 0
    const last = triggerSize.current
    if (!width || (width === last.width && height === last.height)) return
    triggerSize.current = { width, height }
    updateTrigger.current()
  }, [trigger])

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

  // Turning the switch off also dismisses a popover opened from the chip, but
  // keeps whatever was typed (same as an outside click). Editing an existing
  // queue anchor is a separate, explicit action and stays open.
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

  // the button lies on the picture: a right-click there is one on the picture
  const pictureMenu = (e: React.MouseEvent<HTMLButtonElement>) => {
    const picture = selectionKind(editor) === 'image' ? selectedPictureBox(editor) : null
    if (!picture) return
    e.preventDefault()
    e.stopPropagation()
    picture.el.dispatchEvent(
      new MouseEvent('contextmenu', {
        bubbles: true,
        cancelable: true,
        button: 2,
        clientX: e.clientX,
        clientY: e.clientY,
      }),
    )
  }

  const editItem = open?.mode === 'edit' ? getItem(open.qid) : undefined

  return (
    <>
      {trigger && !open && showAskTrigger && (
        <button
          ref={triggerRef}
          className="ai-ask-trigger"
          style={{ left: trigger.left, top: trigger.top }}
          // keep the editor focused and the selection alive
          onMouseDown={(e) => e.preventDefault()}
          onClick={openFromSelection}
          onContextMenu={pictureMenu}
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
                  deleteLabel: t('ribbonGroupDelete'),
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
