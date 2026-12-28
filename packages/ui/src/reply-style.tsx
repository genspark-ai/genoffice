import type React from 'react'
import type { Lang } from '@genoffice/i18n'
import { AI_REPLY_STYLES, type AiReplyStyle } from './ai-panel-prefs'
import { AI_REPLY_STYLE_LABELS } from './ai-reply-style'
import { setAiPanelReplyStyle, useAiPanelPrefs } from './ai-panel-prefs-store'

/**
 * Compact reply-style selector for the shared AI composer. Controls only the
 * voice of chat replies (via the system-prompt suffix), never document edits.
 */
export function ReplyStylePicker({ lang }: { readonly lang: Lang }): React.JSX.Element {
  const { replyStyle } = useAiPanelPrefs()
  const labels = AI_REPLY_STYLE_LABELS[lang] ?? AI_REPLY_STYLE_LABELS.en
  return (
    <label className="ai-reply-style" title={labels.title}>
      <svg
        width="12"
        height="12"
        viewBox="0 0 24 24"
        fill="none"
        stroke="currentColor"
        strokeWidth="2"
        strokeLinecap="round"
        strokeLinejoin="round"
        aria-hidden="true"
      >
        <path d="M12 3l1.9 5.1L19 10l-5.1 1.9L12 17l-1.9-5.1L5 10l5.1-1.9L12 3z" />
        <path d="M19 17l.7 1.8L21.5 19.5l-1.8.7L19 22l-.7-1.8-1.8-.7 1.8-.7L19 17z" />
      </svg>
      <select
        aria-label={labels.title}
        value={replyStyle}
        onChange={(e) => void setAiPanelReplyStyle(e.target.value as AiReplyStyle)}
      >
        {AI_REPLY_STYLES.map((style) => (
          <option key={style} value={style}>
            {labels[style]}
          </option>
        ))}
      </select>
    </label>
  )
}
