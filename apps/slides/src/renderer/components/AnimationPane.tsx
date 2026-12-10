/**
 * Animation pane (right side) — the current page's animation order list: select/reorder/delete/change trigger.
 * The source of truth lives in the main process (the pptx <p:timing>); the list is owned by App
 * and written back wholesale (setAnimations overwrite-style); this only displays and sends back intents.
 */
import React, { useState } from 'react'
import type { AnimEffectKind, AnimationItem } from '../../shared/ipc'
import { animGalleryLabel, motionPathLabel } from '../anim-gallery'
import { animPaneLines, movableAnimRows, pickAnimLine, type AnimLineOf } from '../animation-actions'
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
  /** Pane selection (the timing controls bind to its last row) */
  selected: number[]
  onSelect: (rows: number[]) => void
  /** Move a row one position up/down; a row of the selection takes the selected rows along */
  onMove: (idx: number, dir: -1 | 1, lineOf: AnimLineOf) => void
  onDelete: (idx: number, lineOf: AnimLineOf) => void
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
  // PowerPoint lists an effect laid out by paragraph as one line until it is opened
  const [open, setOpen] = useState<ReadonlySet<string>>(new Set())
  const lines = animPaneLines(items, open)
  const lineOf: AnimLineOf = (row) => lines.find((l) => row >= l.from && row <= l.to)
  const stuck = (i: number, dir: -1 | 1) =>
    movableAnimRows({ animations: items, selAnims: selected }, i, dir, lineOf).length === 0
  const toggle = (key: string) => {
    const next = new Set(open)
    if (!next.delete(key)) next.add(key)
    setOpen(next)
    // a folded effect is selected whole
    const line = animPaneLines(items, next).find((l) => l.key === key)
    if (line && line.to > line.from && selected.some((i) => i >= line.from && i <= line.to)) {
      onSelect(pickAnimLine(selected, line, {}))
    }
  }

  return (
    <aside
      className="comments-pane anim-pane"
      onKeyDown={(e) => {
        if ((e.key !== 'Delete' && e.key !== 'Backspace') || !selected.length) return
        // with the focus in the pane the key is the pane's, not the slide's
        e.preventDefault()
        e.stopPropagation()
        onDelete(selected[0]!, lineOf)
      }}
    >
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

      <div className="comments-list" tabIndex={-1}>
        {items.length === 0 && (
          <div className="comments-empty">
            <p>{t('paneAnimEmpty')}</p>
            <p className="comments-empty-sub">{t('paneAnimEmptySub')}</p>
          </div>
        )}
        {lines.map((line) => {
          const i = line.from
          const it = items[i]!
          const folded = line.to > line.from
          const picked = selected.some((r) => r >= line.from && r <= line.to)
          return (
            <React.Fragment key={i}>
              {heads[i] && (
                <div className="anim-trigger-head">
                  {t('ribbonAnimTriggerOf', { name: it.triggerName ?? '' })}
                </div>
              )}
              <div
                className={`anim-row anim-${animClassOf(it.effect)} ${picked ? 'selected' : ''}`}
                data-anim-rows={line.to - line.from + 1}
                onClick={(e) =>
                  onSelect(
                    pickAnimLine(selected, line, {
                      range: e.shiftKey,
                      toggle: e.metaKey || e.ctrlKey,
                    }),
                  )
                }
                data-tip={`${t(TRIGGER_KEY[it.trigger])} · ${t('paneAnimSeconds', { sec: (it.durationMs / 1000).toFixed(2) })}${it.delayMs ? ` · ${t('paneAnimDelaySeconds', { sec: (it.delayMs / 1000).toFixed(2) })}` : ''}`}
              >
                {line.key ? (
                  <button
                    className={`anim-row-twisty${line.open ? ' open' : ''}`}
                    aria-expanded={!!line.open}
                    aria-label={t(line.open ? 'paneAnimHideSteps' : 'paneAnimShowSteps')}
                    onClick={(e) => {
                      e.stopPropagation()
                      toggle(line.key!)
                    }}
                  >
                    ▸
                  </button>
                ) : (
                  <span className="anim-row-twisty" aria-hidden />
                )}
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
                    {!folded &&
                      it.paragraph != null &&
                      ` · ${t('paneAnimParaN', { n: it.paragraph + 1 })}`}
                  </span>
                </span>
                <span className="anim-row-actions" onClick={(e) => e.stopPropagation()}>
                  <button
                    disabled={stuck(i, -1)}
                    data-tip={t('paneMoveUp')}
                    aria-label={t('paneMoveUp')}
                    onClick={() => onMove(i, -1, lineOf)}
                  >
                    ▲
                  </button>
                  <button
                    disabled={stuck(i, 1)}
                    data-tip={t('paneMoveDown')}
                    aria-label={t('paneMoveDown')}
                    onClick={() => onMove(i, 1, lineOf)}
                  >
                    ▼
                  </button>
                  <button
                    data-tip={t('paneAnimDelete')}
                    aria-label={t('paneAnimDelete')}
                    onClick={() => onDelete(i, lineOf)}
                  >
                    ✕
                  </button>
                </span>
              </div>
            </React.Fragment>
          )
        })}
      </div>
    </aside>
  )
}
