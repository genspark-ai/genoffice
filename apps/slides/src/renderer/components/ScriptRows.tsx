/**
 * A spoken script as rows, a sentence each, and the tools over it: listen, voice what
 * changed, have it reworded. The narration of a slide and the lines of a short film are both
 * edited through these.
 */
import React, { useState } from 'react'
import { useI18n } from '../i18n/locale'
import { clock } from '../narration/prefs'
import type { RewriteKind } from '../narration/generate'

const REWRITES: ReadonlyArray<
  readonly [RewriteKind, 'narrRewriteSpoken' | 'narrRewriteShorter' | 'narrRewriteLonger']
> = [
  ['spoken', 'narrRewriteSpoken'],
  ['shorter', 'narrRewriteShorter'],
  ['longer', 'narrRewriteLonger'],
]

export function ScriptTools({
  playing,
  canListen,
  staleCount,
  working,
  canWrite,
  onListen,
  onVoice,
  onRewrite,
}: {
  playing: boolean
  canListen: boolean
  /** How many sentences wait to be voiced */
  staleCount: number
  working: boolean
  /** A model is set up, so the script can be reworded by it */
  canWrite: boolean
  /** Starts the script playing, or stops it */
  onListen: () => void
  onVoice: () => void
  onRewrite: (kind: RewriteKind) => void
}) {
  const { t } = useI18n()
  const [menu, setMenu] = useState(false)
  return (
    <div className="narr-tools">
      <button disabled={working || !canListen} onClick={onListen}>
        {playing ? `■ ${t('narrStop')}` : `▶ ${t('narrListen')}`}
      </button>
      <button
        className={staleCount ? 'narr-due' : ''}
        disabled={working || staleCount === 0}
        onClick={onVoice}
      >
        {t('narrVoiceN', { n: staleCount })}
      </button>
      <div className="narr-menu-wrap">
        <button
          disabled={working || !canWrite}
          aria-haspopup="menu"
          aria-expanded={menu}
          onClick={() => setMenu((v) => !v)}
          onBlur={() => setMenu(false)}
        >
          {t('narrRewrite')} ▾
        </button>
        {menu && (
          <div className="rb-drop rb-menu narr-menu" role="menu">
            {REWRITES.map(([kind, label]) => (
              <button
                key={kind}
                role="menuitem"
                // before the blur that closes the menu
                onMouseDown={(e) => {
                  e.preventDefault()
                  setMenu(false)
                  onRewrite(kind)
                }}
              >
                {t(label)}
              </button>
            ))}
          </div>
        )}
      </div>
    </div>
  )
}

export function ScriptSentence({
  n,
  text,
  on,
  stale,
  playing,
  working,
  startMs,
  maxLength,
  link,
  children,
  onPick,
  onText,
  onCommit,
}: {
  n: number
  text: string
  /** The sentence is the one picked: its tools are shown */
  on: boolean
  stale: boolean
  playing: boolean
  working: boolean
  /** When the sentence starts in its recording */
  startMs?: number | undefined
  maxLength?: number
  /** What the sentence is tied to, shown under its text */
  link?: React.ReactNode
  /** The tools of the picked sentence */
  children?: React.ReactNode
  onPick: () => void
  onText: (text: string) => void
  onCommit: () => void
}) {
  const { t } = useI18n()
  return (
    <div
      className={`narr-sen${on ? ' on' : ''}${stale ? ' stale' : ''}${playing ? ' playing' : ''}`}
      onClick={() => !on && onPick()}
    >
      <span className="narr-no">{n}</span>
      <div className="narr-sen-main">
        <textarea
          className="narr-text"
          rows={1}
          value={text}
          maxLength={maxLength}
          placeholder={t('narrSentencePlaceholder')}
          aria-label={t('narrSentenceN', { n })}
          disabled={working}
          onFocus={() => !on && onPick()}
          onChange={(e) => onText(e.target.value.replace(/\n/g, ''))}
          onKeyDown={(e) => {
            if (e.key === 'Enter') {
              e.preventDefault()
              e.currentTarget.blur()
            }
          }}
          onBlur={onCommit}
        />
        <div className="narr-meta">
          {link}
          <span className="narr-meta-gap" />
          {stale ? (
            <span className="narr-stale">{t('narrStale')}</span>
          ) : (
            startMs != null && <span className="narr-time">{clock(startMs)}</span>
          )}
        </div>
        {on && <div className="narr-sen-tools">{children}</div>}
      </div>
    </div>
  )
}
