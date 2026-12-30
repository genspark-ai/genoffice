/**
 * Video tab: the two videos a deck can become, each a group that opens with its own Generate.
 * The narrated video's group goes on to its script, voicing, settings, preview and export;
 * the settings open from one button that reads back what is chosen.
 */
import React, { type Dispatch, type SetStateAction } from 'react'
import { Dropdown } from '@genoffice/ui'
import { IconAiNarratedVideo, IconAiShortFilm } from './icons'
import { Sg } from './ribbon-glyphs'
import { BIG, Group, RbCaret, type InsertDropKey } from './ribbon-shared'
import { useI18n } from '../i18n/locale'
import { pointerOptions } from '../narration/pointer-options'
import { MUSIC, POINTERS, narrationSpeeds } from '../narration/prefs'
import type { NarrationState } from '../narration/use-narration'
import { voiceOptions } from '../narration/voices'
import { VoicePicker } from './VoicePicker'

function Segments<V extends string | number | boolean>({
  label,
  value,
  options,
  onPick,
}: {
  label: string
  value: V
  options: readonly (readonly [V, string])[]
  onPick: (value: V) => void
}) {
  return (
    <div className="rb-video-seg" role="radiogroup" aria-label={label}>
      {options.map(([v, text]) => (
        <button
          key={String(v)}
          role="radio"
          aria-checked={v === value}
          className={v === value ? 'active' : ''}
          onClick={() => onPick(v)}
        >
          {text}
        </button>
      ))}
    </div>
  )
}

export function RibbonNarrateTab({
  hasDoc,
  canFilm,
  narration,
  paneOpen,
  drop,
  setDrop,
  onTogglePane,
  onGenerate,
  onFilm,
  onPreview,
  onExportVideo,
}: {
  hasDoc: boolean
  /** The deck has something to make a film of */
  canFilm: boolean
  narration: NarrationState
  paneOpen: boolean
  drop: InsertDropKey | null
  setDrop: Dispatch<SetStateAction<InsertDropKey | null>>
  onTogglePane: () => void
  onGenerate: () => void
  onFilm: () => void
  onPreview: () => void
  onExportVideo: () => void
}) {
  const { t } = useI18n()
  const { prefs, setPrefs, voices, overview, busy } = narration
  const voiceList = voiceOptions(voices, prefs.voice, narration.ownVoice, {
    default: t('narrVoiceDefault'),
    own: t('narrVoiceOwn'),
    ownSetup: t('narrVoiceOwnSetup'),
  })
  const due = overview.flatMap((o, i) => (o.sentences > 0 && o.stale > 0 ? [i] : []))
  const scripted = overview.flatMap((o, i) => (o.sentences > 0 ? [i] : []))
  // nothing to play or export until a sentence has a voice, nor while one is being made
  const ready = !busy && overview.some((o) => o.sentences > 0 && o.audioMs != null)
  const voiceName = voiceList.find((o) => o.value === prefs.voice)?.label ?? t('narrVoiceDefault')
  const toggle = (key: InsertDropKey) => (e: React.MouseEvent) => {
    e.stopPropagation()
    setDrop((v) => (v === key ? null : key))
  }
  return (
    <>
      <Group label={t('videoGroupNarrated')} groupId="videoNarrated">
        <button
          className="rb-big rb-video-ai rb-video-narrated"
          disabled={!hasDoc || !!busy}
          data-tip={`${t('videoKindNarratedSub')} — ${t('ribbonAiCreditNote')}`}
          onClick={onGenerate}
        >
          <span className="rb-big-icon">
            <span className="ai-feature-icon" aria-hidden="true">
              <IconAiNarratedVideo />
            </span>
          </span>
          <span>{t('narrAiBtn')}</span>
        </button>
        <button
          className={`rb-big ${paneOpen ? 'active' : ''}`}
          disabled={!hasDoc}
          data-tip={t('narrPaneTip')}
          onClick={onTogglePane}
        >
          <span className="rb-big-icon">
            <Sg name="animPane" size={BIG} />
          </span>
          <span>{t('narrPane')}</span>
        </button>
        <button
          className="rb-big"
          disabled={!hasDoc || !!busy || scripted.length === 0}
          data-tip={t('narrVoiceAllTip')}
          // a changed voice or speed voices every slide again; otherwise only what is due
          onClick={() => void narration.voice(scripted)}
        >
          <span className="rb-big-icon">
            <Sg name="recordNarration" size={BIG} />
          </span>
          <span>{due.length ? t('narrVoiceDue', { n: due.length }) : t('narrVoiceAll')}</span>
        </button>
        <div className="rb-drop-wrap">
          <button
            className={`rb-video-summary${drop === 'narrSettings' ? ' active' : ''}`}
            disabled={!hasDoc}
            aria-haspopup="dialog"
            aria-expanded={drop === 'narrSettings'}
            data-tip={t('narrSettingsTip')}
            onMouseDown={(e) => e.stopPropagation()}
            onClick={toggle('narrSettings')}
          >
            <span className="rb-video-summary-head">
              {t('narrSettings')}
              <RbCaret />
            </span>
            <b>{[voiceName, `${prefs.speed}×`].filter(Boolean).join(' · ')}</b>
            <small>
              {[
                `${t('narrPointer')}: ${t(POINTERS.find(([v]) => v === prefs.pointer)![1])}`,
                `${t('narrSubtitles')}: ${t(prefs.subtitles ? 'narrOn' : 'narrOff')}`,
              ].join(' · ')}
            </small>
          </button>
          {drop === 'narrSettings' && (
            <div
              className="rb-drop rb-video-settings"
              role="dialog"
              aria-label={t('narrSettings')}
              onMouseDown={(e) => e.stopPropagation()}
            >
              <h4>{t('narrSettingsWho')}</h4>
              <span>{t('narrVoiceLabel')}</span>
              <VoicePicker narration={narration} />
              <span>{t('narrSpeed')}</span>
              <Segments
                label={t('narrSpeed')}
                value={prefs.speed}
                options={narrationSpeeds(prefs.voice).map((v) => [v, `${v}×`] as const)}
                onPick={(speed) => setPrefs({ speed })}
              />
              <h4>{t('narrSettingsShow')}</h4>
              <span>{t('narrPointer')}</span>
              <Dropdown
                value={prefs.pointer}
                ariaLabel={t('narrPointer')}
                options={pointerOptions(t)}
                onPick={(pointer) => setPrefs({ pointer })}
              />
              <span>{t('narrSubtitles')}</span>
              <Segments
                label={t('narrSubtitles')}
                value={prefs.subtitles}
                options={[
                  [true, t('narrOn')],
                  [false, t('narrOff')],
                ]}
                onPick={(subtitles) => setPrefs({ subtitles })}
              />
              <h4>{t('narrSettingsSound')}</h4>
              <span>{t('narrMusic')}</span>
              <Segments
                label={t('narrMusic')}
                value={prefs.music}
                options={MUSIC.map(([v, k]) => [v, t(k)] as const)}
                onPick={(music) => setPrefs({ music })}
              />
            </div>
          )}
        </div>
        <button
          className="rb-big"
          disabled={!hasDoc || !ready}
          data-tip={t('narrPreviewTip')}
          onClick={onPreview}
        >
          <span className="rb-big-icon">
            <Sg name="playFromStart" size={BIG} />
          </span>
          <span>{t('narrPreview')}</span>
        </button>
        <button className="rb-big" disabled={!hasDoc || !ready} onClick={onExportVideo}>
          <span className="rb-big-icon">
            <Sg name="video" size={BIG} />
          </span>
          <span>{t('narrExport')}</span>
        </button>
      </Group>
      <div className="ribbon-sep" />
      <Group label={t('videoGroupFilm')} groupId="videoFilm">
        <button
          className="rb-big rb-video-ai rb-video-film"
          disabled={!canFilm}
          data-tip={`${t('videoKindFilmSub')} — ${t('ribbonAiCreditNote')}`}
          onClick={onFilm}
        >
          <span className="rb-big-icon">
            <span className="ai-feature-icon" aria-hidden="true">
              <IconAiShortFilm />
            </span>
          </span>
          <span>{t('filmAiBtn')}</span>
        </button>
      </Group>
    </>
  )
}
