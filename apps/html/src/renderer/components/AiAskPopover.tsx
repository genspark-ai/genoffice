/**
 * Anchored input for annotating the selected preview element with one AI edit
 * (slides/docs parity). Mounted at the app root in viewport coordinates: the
 * preview stage zooms its host, so the popover must not live inside it.
 */
import { useLayoutEffect, useState } from 'react'
import type { ReactElement } from 'react'
import { AiAskBox, aiAskStartsRtl, type AiAskIconName } from '@genoffice/ui'
import { useI18n, type StringKey } from '../i18n/locale'
import { EDIT_INSTRUCTION_MAX, EDIT_QUEUE_MAX } from '../ai/edit-queue'

/** viewport rect of the anchor (the selected element) */
export interface AnchorRect {
  left: number
  top: number
  right: number
  bottom: number
  /** band the popover must stay inside — the preview stage, so it never covers the ribbon */
  viewTop: number
  viewBottom: number
}

export interface AskTarget {
  tag: string
  excerpt: string
}

export type AskMode = { kind: 'new' } | { kind: 'edit'; qid: string }

interface Props {
  target: AskTarget
  mode: AskMode
  /** new: a request left unsent earlier; edit: the queued instruction */
  initialText: string
  onDraft: (text: string) => void
  /** null hides the popover (element gone or scrolled out) */
  getAnchorRect: () => AnchorRect | null
  /** new: add to queue; edit: update the queued instruction */
  onSubmit: (text: string) => void
  onClose: () => void
  onSendNow: (text: string) => void
  onRemove: () => void
  /** disables "Add to queue" only; sending now never touches the queue */
  queueFull: boolean
}

const TEXT_TAGS = new Set([
  'p',
  'h1',
  'h2',
  'h3',
  'h4',
  'h5',
  'h6',
  'li',
  'td',
  'th',
  'blockquote',
  'span',
  'a',
  'strong',
  'em',
  'label',
  'figcaption',
  'caption',
  'dd',
  'dt',
  'summary',
  'button',
])

interface QuickAction {
  icon: AiAskIconName
  /** the instruction the AI gets */
  prompt: StringKey
  /** what the menu says, where the instruction is too long for it */
  label?: StringKey
  /** needs the user's own words: goes into the field instead of running */
  fill?: boolean
}

const RECOLOR: QuickAction = { icon: 'recolor', prompt: 'aiChipRecolor', fill: true }

function quickActions(target: AskTarget): QuickAction[] {
  if (target.tag === 'img' || target.tag === 'picture' || target.tag === 'svg')
    return [{ icon: 'image', prompt: 'aiChipReplaceImage', fill: true }, RECOLOR]
  if (target.tag === 'table')
    return [{ icon: 'table', prompt: 'aiChipTableEdit', fill: true }, RECOLOR]
  if (TEXT_TAGS.has(target.tag) && !target.excerpt.startsWith('<'))
    return [
      { icon: 'polish', prompt: 'aiChipPolish', label: 'aiAskPolish' },
      { icon: 'shorten', prompt: 'aiChipShorten', label: 'aiAskShorten' },
      { icon: 'expand', prompt: 'aiChipExpand', label: 'aiAskExpand' },
      { icon: 'grammar', prompt: 'aiChipFixGrammar' },
    ]
  return [{ icon: 'unify', prompt: 'aiChipUnify' }, RECOLOR]
}

export function AiAskPopover({
  target,
  mode,
  initialText,
  onDraft,
  getAnchorRect,
  onSubmit,
  onClose,
  onSendNow,
  onRemove,
  queueFull,
}: Props): ReactElement {
  const { t } = useI18n()
  const [rect, setRect] = useState<AnchorRect | null>(() => getAnchorRect())

  useLayoutEffect(() => {
    const update = () => setRect(getAnchorRect())
    update()
    window.addEventListener('resize', update)
    return () => window.removeEventListener('resize', update)
  }, [getAnchorRect])

  const title = t(mode.kind === 'edit' ? 'aiAskEditTitle' : 'aiAskTitle')
  return (
    <AiAskBox
      anchor={rect}
      // an element without text of its own is excerpted as its tag
      rtl={aiAskStartsRtl(target.excerpt.startsWith('<') ? undefined : target.excerpt)}
      band={rect ? { top: rect.viewTop, bottom: rect.viewBottom } : undefined}
      label={`${title} <${target.tag}>`}
      placeholder={t('aiAskPlaceholder')}
      sendLabel={t('aiAskSendNow')}
      maxLength={EDIT_INSTRUCTION_MAX}
      initialText={initialText}
      actions={quickActions(target).map(({ icon, prompt, label, fill }) => ({
        icon,
        prompt: t(prompt),
        label: t(label ?? prompt),
        fill,
      }))}
      onDraft={onDraft}
      onSend={onSendNow}
      queue={{
        label: t('aiAskQueue'),
        fullTip: queueFull ? t('aiQueueFullNotice', { max: EDIT_QUEUE_MAX }) : undefined,
        onAdd: onSubmit,
      }}
      edit={
        mode.kind === 'edit'
          ? {
              deleteLabel: t('aiAskDelete'),
              updateLabel: t('aiAskUpdate'),
              onDelete: onRemove,
              onUpdate: onSubmit,
            }
          : undefined
      }
      onClose={onClose}
      closeOnBlur
    />
  )
}
