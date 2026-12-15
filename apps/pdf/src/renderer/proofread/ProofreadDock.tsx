/**
 * The proofread review dock (phase one): progress + stop while the pass runs,
 * then the collected suggestions as a list — page, error-type badge, the
 * quoted original against the proposed correction. Clicking a row jumps the
 * viewer to its page; phase two replaces that with on-page annotation landing
 * on the quads each row already carries. The parsed doc never shows up here:
 * only suggestions, like Word's results list.
 */
import type { ReactElement } from 'react'

import { t } from '../i18n/locale'
import type { PdfProofreadSuggestion } from './pass'

/** idle → running → (review | stopped): the pass's own lifecycle */
export type ProofreadPhase = 'idle' | 'running' | 'review' | 'stopped'

export interface ProofreadDockUiState {
  phase: ProofreadPhase
  done: number
  total: number
}

export interface ProofreadDockProps {
  ui: ProofreadDockUiState
  suggestions: PdfProofreadSuggestion[]
  /** 1-based page: the viewer scrolls there and flashes the row's spot */
  onJump: (page: number) => void
  onStop: () => void
  onClose: () => void
}

export function ProofreadDock({
  ui,
  suggestions,
  onJump,
  onStop,
  onClose,
}: ProofreadDockProps): ReactElement | null {
  if (ui.phase === 'idle') return null
  const running = ui.phase === 'running'
  return (
    <div className="pdf-proofread-dock" role="region" aria-label={t('pdfProofreadDockTitle')}>
      <header className="pdf-proofread-head">
        <span className="pdf-proofread-title">{t('pdfProofreadDockTitle')}</span>
        {running && (
          <span className="pdf-proofread-progress">
            {t('pdfProofreadRunning', { done: ui.done, total: ui.total })}
          </span>
        )}
        {running ? (
          <button className="pdf-proofread-close" onClick={onStop}>
            {t('pdfProofreadStop')}
          </button>
        ) : (
          <button
            className="pdf-proofread-close"
            aria-label={t('pdfProofreadClose')}
            onClick={onClose}
          >
            ×
          </button>
        )}
      </header>
      {running && (
        <div className="pdf-proofread-bar">
          <div
            className="pdf-proofread-bar-fill"
            style={{ width: ui.total > 0 ? `${Math.round((ui.done / ui.total) * 100)}%` : '0%' }}
          />
        </div>
      )}
      {suggestions.length > 0 && (
        <ul className="pdf-proofread-list">
          {suggestions.map((s) => (
            <li key={s.id}>
              <button
                className="pdf-proofread-row"
                onClick={() => onJump(s.page)}
                title={t('pdfProofreadPage', { page: s.page })}
              >
                <span className="pdf-proofread-row-meta">
                  <span className={`pdf-proofread-badge badge-${s.typeKey}`}>{t(s.typeKey)}</span>
                  <span className="pdf-proofread-page">
                    {t('pdfProofreadPage', { page: s.page })}
                  </span>
                </span>
                <span className="pdf-proofread-row-body">
                  {s.original !== '' && <del>{s.original}</del>}
                  {s.original !== '' && ' → '}
                  <ins>{s.correction}</ins>
                </span>
              </button>
            </li>
          ))}
        </ul>
      )}
      {!running && suggestions.length === 0 && ui.phase !== 'stopped' && (
        <div className="pdf-proofread-empty">{t('pdfProofreadClean')}</div>
      )}
    </div>
  )
}
