import React, { useState } from 'react'
import type { Lang } from '@genoffice/i18n'
import { AI_PANEL_SIDE_LABELS } from './strings-ai-panel-side'
import type { AiPanelPrefs, AiPanelSide } from './ai-panel-prefs'
import { applyAiPanelPrefs, useAiPanelPrefs } from './ai-panel-prefs-store'

export function AiPanelSideButton({
  lang,
  onMove,
}: {
  lang: Lang
  onMove: (side: AiPanelSide) => Promise<AiPanelPrefs>
}) {
  const { side } = useAiPanelPrefs()
  const [pending, setPending] = useState(false)
  const destination = side === 'left' ? 'right' : 'left'
  const label = AI_PANEL_SIDE_LABELS[lang][destination]
  const move = async () => {
    setPending(true)
    try {
      applyAiPanelPrefs(await onMove(destination))
    } catch (error) {
      console.error('[ai-panel] Failed to save panel position:', error)
    } finally {
      setPending(false)
    }
  }
  return (
    <button
      type="button"
      className="ai-header-btn ai-panel-side-button"
      data-tip={label}
      aria-label={label}
      disabled={pending}
      onClick={() => void move()}
    >
      {/* same box and line as the collapse button beside it in every app:
          15px on the 16 grid, 1.248 units = the 1.17px chrome-icon line */}
      <svg
        width="15"
        height="15"
        viewBox="0 0 16 16"
        fill="none"
        stroke="currentColor"
        strokeWidth="1.248"
        strokeLinecap="round"
        strokeLinejoin="round"
        aria-hidden="true"
        style={destination === 'left' ? { transform: 'scaleX(-1)' } : undefined}
      >
        {/* two opposed arrows, no frame (framed glyphs are kept for collapse);
            the top arrow points where the panel will go, so panel-on-right
            mirrors it */}
        <path d="M2.5 5.5h11M11 3l2.5 2.5L11 8" />
        <path d="M13.5 10.5h-11M5 8l-2.5 2.5L5 13" />
      </svg>
    </button>
  )
}
