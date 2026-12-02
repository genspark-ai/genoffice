/**
 * Animation pane (right side) — the current page's animation order list: select/reorder/delete/change trigger.
 * The source of truth lives in the main process (the pptx <p:timing>); the list is owned by App
 * and written back wholesale (setAnimations overwrite-style); this only displays and sends back intents.
 */
import React from 'react'
import type { AnimEffectKind, AnimationItem } from '../../shared/ipc'
import { animGalleryLabel, motionPathLabel } from '../anim-gallery'
import { animClassOf, animGalleryKind } from '../animation-play'
import { useI18n, type StringKey } from '../i18n/locale'
import { IconSidebarCollapse } from './icons'

// the pane's own names; every other effect goes by its gallery name
const EFFECT_KEY: Partial<Record<AnimEffectKind, StringKey>> = {
  appear: 'paneAnimEffAppear',
  fade: 'paneAnimEffFade',
  flyIn: 'paneAnimEffFlyIn',
  wipe: 'paneAnimEffWipe',
  wipeDown: 'paneAnimEffWipeDown',
  splitIn: 'paneAnimEffSplitIn',
  bounce: 'paneAnimEffBounce',
  flipIn: 'paneAnimEffFlipIn',
  pulse: 'paneAnimEffPulse',
  spin: 'paneAnimEffSpin',
  grow: 'paneAnimEffGrow',
  teeter: 'paneAnimEffTeeter',
  disappear: 'paneAnimEffDisappear',
  fadeOut: 'paneAnimEffFadeOut',
  flyOut: 'paneAnimEffFlyOut',
  wipeOut: 'paneAnimEffWipeOut',
  shrink: 'paneAnimEffShrink',
  motionPath: 'paneAnimEffMotionPath',
  mediaPlay: 'paneAnimEffMediaPlay',
  mediaPause: 'paneAnimEffMediaPause',
  mediaStop: 'paneAnimEffMediaStop',
}

const TRIGGER_GLYPH = { onClick: '🖱', withPrev: '⇉', afterPrev: '⏱' } as const
const TRIGGER_KEY = {
  onClick: 'paneAnimTrigOnClick',
  withPrev: 'paneAnimTrigWithPrev',
  afterPrev: 'paneAnimTrigAfterPrev',
} as const satisfies Record<string, StringKey>

interface Props {
  slideIndex: number
  items: AnimationItem[]
  /** Pane selection (the timing controls bind to it); -1 = none */
  selected: number
  onSelect: (idx: number) => void
  /** Move up/down one position */
  onMove: (idx: number, dir: -1 | 1) => void
  onDelete: (idx: number) => void
  /** Play preview */
  onPreview: () => void
  onCollapse: () => void
}

export function AnimationPane({
  slideIndex,
  items,
  selected,
  onSelect,
  onMove,
  onDelete,
  onPreview,
  onCollapse,
}: Props) {
  const { t } = useI18n()
  // Step numbering: onClick increments; withPrev/afterPrev share the previous entry's number (0 = auto-play)
  // an object's triggered effects count their own clicks, under that object's heading
  const stepNos: number[] = []
  const heads: boolean[] = []
  let no = 0
  items.forEach((it, i) => {
    const head = it.triggerId != null && it.triggerId !== items[i - 1]?.triggerId
    if (head) no = 0
    if (it.trigger === 'onClick' || head) no++
    stepNos.push(no)
    heads.push(head)
  })
  const sameList = (i: number, j: number) => items[i]?.triggerId === items[j]?.triggerId

  return (
    <aside className="comments-pane anim-pane">
      <div className="ai-panel-header">
        <span className="ai-panel-title">{t('paneAnimTitle', { n: slideIndex + 1 })}</span>
        <div className="ai-panel-header-actions">
          <button
            className="ai-header-btn"
            disabled={items.length === 0}
            onClick={onPreview}
            data-tip={t('paneAnimPreview')}
            aria-label={t('paneAnimPreview')}
          >
            ▶
          </button>
          <button
            className="ai-header-btn"
            onClick={onCollapse}
            data-tip={t('paneAnimCollapse')}
            aria-label={t('paneAnimCollapse')}
          >
            <IconSidebarCollapse size={15} />
          </button>
        </div>
      </div>

      <div className="comments-list">
        {items.length === 0 && (
          <div className="comments-empty">
            <p>{t('paneAnimEmpty')}</p>
            <p className="comments-empty-sub">{t('paneAnimEmptySub')}</p>
          </div>
        )}
        {items.map((it, i) => (
          <React.Fragment key={i}>
            {heads[i] && (
              <div className="anim-trigger-head">
                {t('ribbonAnimTriggerOf', { name: it.triggerName ?? '' })}
              </div>
            )}
            <div
              className={`anim-row anim-${animClassOf(it.effect)} ${selected === i ? 'selected' : ''}`}
              onClick={() => onSelect(selected === i ? -1 : i)}
              data-tip={`${t(TRIGGER_KEY[it.trigger])} · ${t('paneAnimSeconds', { sec: (it.durationMs / 1000).toFixed(2) })}${it.delayMs ? ` · ${t('paneAnimDelaySeconds', { sec: (it.delayMs / 1000).toFixed(2) })}` : ''}`}
            >
              <span className="anim-row-no">{stepNos[i] || ''}</span>
              <span className="anim-row-trigger" data-tip={t(TRIGGER_KEY[it.trigger])}>
                {TRIGGER_GLYPH[it.trigger]}
              </span>
              <span className="anim-row-main">
                <span className="anim-row-effect">
                  {t(
                    motionPathLabel(it) ??
                      EFFECT_KEY[animGalleryKind(it)] ??
                      animGalleryLabel(it.effect) ??
                      'paneAnimEffMotionPath',
                  )}
                </span>
                <span className="anim-row-target">
                  {it.targetName}
                  {it.paragraph != null && ` · ${t('paneAnimParaN', { n: it.paragraph + 1 })}`}
                </span>
              </span>
              <span className="anim-row-actions" onClick={(e) => e.stopPropagation()}>
                <button
                  disabled={i === 0 || !sameList(i, i - 1)}
                  data-tip={t('paneMoveUp')}
                  aria-label={t('paneMoveUp')}
                  onClick={() => onMove(i, -1)}
                >
                  ▲
                </button>
                <button
                  disabled={i === items.length - 1 || !sameList(i, i + 1)}
                  data-tip={t('paneMoveDown')}
                  aria-label={t('paneMoveDown')}
                  onClick={() => onMove(i, 1)}
                >
                  ▼
                </button>
                <button
                  data-tip={t('paneAnimDelete')}
                  aria-label={t('paneAnimDelete')}
                  onClick={() => onDelete(i)}
                >
                  ✕
                </button>
              </span>
            </div>
          </React.Fragment>
        ))}
      </div>
    </aside>
  )
}
