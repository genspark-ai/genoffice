/**
 * Anchored "Ask AI" popover opened from the selection markup bar: captures one
 * instruction about the selected passage and sends it immediately as a normal
 * selection-scoped run (pdf deliberately has no edit queue — pending notes are
 * the durable way to mark work for later).
 *
 * Mounted at the app root with fixed positioning; the anchor rect is captured
 * when the popover opens (the native selection collapses once the input takes
 * focus, so nothing here re-reads the live selection).
 */
import type { ReactElement } from 'react'
import { AiAskBox, aiAskStartsRtl, type AiAskAnchor, type AiAskIconName } from '@genoffice/ui'
import { useI18n, type StringKey } from './i18n/locale'

const INSTRUCTION_MAX = 500

interface QuickAction {
  icon: AiAskIconName
  /** the instruction the AI gets */
  prompt: StringKey
  /** what the menu says */
  label: StringKey
  /** needs the user's own words: goes into the field instead of running */
  fill?: boolean
}

const READ_ACTIONS: QuickAction[] = [
  { icon: 'explain', prompt: 'aiChipExplain', label: 'aiAskExplain' },
  { icon: 'translate', prompt: 'aiChipTranslate', label: 'aiAskTranslate' },
  { icon: 'summarize', prompt: 'aiChipSummarizePassage', label: 'aiAskSummarize' },
]
const REWRITE: QuickAction = {
  icon: 'rewrite',
  prompt: 'aiChipRewritePassage',
  label: 'aiAskRewrite',
  fill: true,
}

export function AiAskPopover({
  rect,
  excerpt,
  readOnly,
  draft,
  onDraft,
  onSend,
  onClose,
}: {
  rect: AiAskAnchor
  /** the selected text; its script decides which side the popover lines up with */
  excerpt: string
  /** encrypted documents hide the edit-oriented action */
  readOnly: boolean
  /** a request left unsent earlier */
  draft: string
  onDraft: (text: string) => void
  onSend: (text: string) => void
  onClose: () => void
}): ReactElement {
  const { t } = useI18n()
  const actions = readOnly ? READ_ACTIONS : [...READ_ACTIONS, REWRITE]
  return (
    <AiAskBox
      anchor={rect}
      rtl={aiAskStartsRtl(excerpt)}
      label={t('aiAskTitle')}
      placeholder={t('aiAskPlaceholder')}
      sendLabel={t('aiSend')}
      maxLength={INSTRUCTION_MAX}
      initialText={draft}
      actions={actions.map(({ icon, prompt, label, fill }) => ({
        icon,
        prompt: t(prompt),
        label: t(label),
        fill,
      }))}
      onDraft={onDraft}
      onSend={onSend}
      onClose={onClose}
    />
  )
}
