import React, { useLayoutEffect, useRef, useState } from 'react'
import { AiAskBox, IconAiSpark, useAiPanelPrefs } from '@genoffice/ui'
import { useI18n } from '../i18n/locale'
import {
  selectionAskPosition,
  type SelectionAskAnchor,
  type SelectionAskPosition,
} from './selection-ask'

interface Props {
  anchor: SelectionAskAnchor
  range: string
  /** a request left unsent earlier; the owner drops it with the workbook */
  draft: { current: string }
  onSend: (instruction: string) => void
  onDismiss: () => void
}

const MAX_INSTRUCTION = 2000

/** Grid-selection Ask AI trigger and its send-now popover. */
export function AiSelectionAsk({
  anchor,
  range,
  draft,
  onSend,
  onDismiss,
}: Props): React.JSX.Element | null {
  const { t } = useI18n()
  const showAskTrigger = useAiPanelPrefs().showAiAskTrigger
  const [open, setOpen] = useState(false)
  const [triggerPlacement, setTriggerPlacement] = useState<{
    position: SelectionAskPosition
    width: number
    height: number
  } | null>(null)
  const triggerRef = useRef<HTMLDivElement>(null)
  const askLabel = t('aiAskBtn')

  useLayoutEffect(() => {
    if (open || !triggerRef.current) return
    const width = triggerRef.current.offsetWidth
    const height = triggerRef.current.offsetHeight
    setTriggerPlacement({
      position: selectionAskPosition(anchor.pointer, anchor.bounds, width, height),
      width,
      height,
    })
  }, [anchor, askLabel, open, showAskTrigger])

  if (!open) {
    if (!showAskTrigger) return null
    return (
      <div
        ref={triggerRef}
        className="ai-ask-entry"
        style={{
          left: triggerPlacement?.position.left ?? anchor.pointer.x,
          top: triggerPlacement?.position.top ?? anchor.pointer.y,
          visibility: triggerPlacement ? 'visible' : 'hidden',
        }}
        onMouseDown={(event) => event.preventDefault()}
      >
        <button type="button" className="ai-ask-trigger" onClick={() => setOpen(true)}>
          <IconAiSpark />
          {askLabel}
        </button>
        <button
          type="button"
          className="ai-ask-dismiss"
          aria-label={t('appClose')}
          onClick={onDismiss}
        >
          ×
        </button>
      </div>
    )
  }

  const left = triggerPlacement?.position.left ?? anchor.pointer.x
  const top = triggerPlacement?.position.top ?? anchor.pointer.y
  return (
    <AiAskBox
      // beside the trigger where the selection could not be measured
      anchor={
        anchor.selection ?? {
          left,
          top,
          right: left + (triggerPlacement?.width ?? 0),
          bottom: top + (triggerPlacement?.height ?? 0),
        }
      }
      rtl={anchor.rtl}
      label={`${askLabel} ${range}`}
      placeholder={t('aiComposerPlaceholder')}
      sendLabel={t('aiSend')}
      maxLength={MAX_INSTRUCTION}
      initialText={draft.current}
      actions={[
        { icon: 'chart', label: t('aiAnalyzeBtn'), prompt: t('aiAnalyzePrompt') },
        { icon: 'verify', label: t('aiCheckBtn'), prompt: t('aiCheckPrompt') },
      ]}
      onDraft={(text) => {
        draft.current = text
      }}
      onSend={(instruction) => {
        onSend(instruction)
        onDismiss()
      }}
      onClose={onDismiss}
    />
  )
}
