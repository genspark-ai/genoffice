/**
 * The slide's narration script, a sentence a row: reword it, say how a word is read, link it
 * to the object it is about (pick the sentence, then the object on the slide), listen to it,
 * voice what changed.
 */
import React, { useEffect, useRef, useState } from 'react'
import { IconSidebarCollapse } from './icons'
import { ScriptSentence, ScriptTools } from './ScriptRows'
import { useI18n } from '../i18n/locale'
import { clock } from '../narration/prefs'
import { narrationTarget } from '../narration/questions'
import type { NarrationSentenceEdit, NarrationState } from '../narration/use-narration'

type Row = NarrationSentenceEdit & {
  targetName?: string
  startMs?: number
  stale?: boolean
}

const edits = (rows: Row[]): NarrationSentenceEdit[] =>
  rows
    .filter((r) => r.text.trim())
    .map(({ text, say, sourceId, paragraph, action, also }) => ({
      text,
      ...(say?.trim() ? { say } : {}),
      ...(sourceId
        ? {
            sourceId,
            ...(paragraph != null ? { paragraph } : {}),
            action,
            ...(also?.length
              ? {
                  also: also.map((a) => ({
                    sourceId: a.sourceId,
                    ...(a.paragraph != null ? { paragraph: a.paragraph } : {}),
                  })),
                }
              : {}),
          }
        : {}),
    }))

const linked = (r: Row | undefined): string[] =>
  r?.sourceId ? [r.sourceId, ...(r.also ?? []).map((a) => a.sourceId)] : []

export function NarrationPane({
  slideIndex,
  narration,
  selectedIds,
  nameOf,
  canWrite,
  onSelect,
  onWrite,
  onCollapse,
}: {
  slideIndex: number
  narration: NarrationState
  selectedIds: string[]
  /** What the object is called, for a link made here before the document names it */
  nameOf: (sourceId: string) => string
  /** A model is set up, so the script can be written and reworded by it */
  canWrite: boolean
  onSelect: (ids: string[]) => void
  /** Open the Generate dialog for this slide */
  onWrite: () => void
  onCollapse: () => void
}) {
  const { t } = useI18n()
  const { view, overview, busy } = narration
  const [rows, setRows] = useState<Row[]>([])
  const [on, setOn] = useState<number | null>(null)
  const [playing, setPlaying] = useState<number | null>(null)
  const audioRef = useRef<HTMLAudioElement | null>(null)
  const rowsRef = useRef(rows)
  rowsRef.current = rows
  const selKey = useRef('')

  const stored = JSON.stringify(view?.sentences ?? [])
  useEffect(() => {
    setRows((JSON.parse(stored) as Row[]).map((r) => ({ ...r })))
  }, [stored, slideIndex])

  const stop = (): void => {
    audioRef.current?.pause()
    audioRef.current = null
    setPlaying(null)
  }
  // the audio belongs to the slide and the script it was made from
  useEffect(() => stop, [stored, slideIndex])
  useEffect(() => {
    setOn(null)
  }, [slideIndex])

  const commit = (next: Row[]): void => {
    setRows(next)
    if (JSON.stringify(edits(next)) !== JSON.stringify(edits(JSON.parse(stored) as Row[])))
      void narration.save(slideIndex, edits(next))
  }

  // picking objects while a sentence is picked links them: the first picked is the one
  // the sentence is about, the others are shown with it
  useEffect(() => {
    const key = selectedIds.join(',')
    if (key === selKey.current) return
    selKey.current = key
    if (on == null || !selectedIds.length) return
    const [id, ...others] = selectedIds as [string, ...string[]]
    const cur = rowsRef.current
    const row = cur[on]
    const had = linked(row)
    // the same objects picked again, in whatever order, are no change
    if (!row || (had.length === selectedIds.length && had.every((x) => selectedIds.includes(x))))
      return
    const same = row.sourceId === id
    // a sentence linked before keeps the action it has; a new link comes in unless the
    // object did already
    const shown = cur.some((r, i) => i < on && r.action !== 'highlight' && linked(r).includes(id))
    commit(
      cur.map((r, i) =>
        i === on
          ? {
              ...r,
              sourceId: id,
              paragraph: same ? r.paragraph : undefined,
              action: row.sourceId && row.action ? row.action : shown ? 'highlight' : 'appear',
              targetName: nameOf(id),
              also: others.length
                ? others.map((sourceId) => ({
                    ...(r.also?.find((a) => a.sourceId === sourceId) ?? {}),
                    sourceId,
                    targetName: nameOf(sourceId),
                  }))
                : undefined,
            }
          : r,
      ),
    )
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [selectedIds])

  const pick = (i: number): void => {
    setOn(i)
    const ids = linked(rows[i])
    // nothing picked for a sentence that points at nothing: the next click on any object,
    // the one picked until now too, is a change and links it
    selKey.current = ids.join(',')
    onSelect(ids)
  }

  const patch = (i: number, p: Partial<Row>): void =>
    setRows((cur) => cur.map((r, k) => (k === i ? { ...r, ...p } : r)))

  const listen = async (from = 0): Promise<void> => {
    stop()
    const url = await window.slidesApi.narrationAudio(slideIndex)
    if (!url) return
    const audio = new Audio(url)
    audioRef.current = audio
    audio.playbackRate = 1
    audio.currentTime = from / 1000
    const at = (): void => {
      const ms = audio.currentTime * 1000
      const i = (view?.sentences ?? []).findIndex(
        (s) => s.startMs != null && s.endMs != null && ms >= s.startMs && ms < s.endMs,
      )
      setPlaying(i < 0 ? null : i)
    }
    audio.ontimeupdate = at
    audio.onended = () => {
      if (audioRef.current === audio) stop()
    }
    setPlaying(0)
    void audio.play().catch(stop)
  }

  const staleCount = rows.filter((r) => r.stale !== false).length
  const pageMs = view?.audioMs ?? 0
  const totalMs = overview.reduce((n, o) => n + (o.audioMs ?? 0), 0)
  const working = busy != null

  return (
    <aside className="comments-pane narr-pane">
      <div className="ai-panel-header">
        <span className="ai-panel-title">{t('narrPaneTitle', { n: slideIndex + 1 })}</span>
        <div className="ai-panel-header-actions">
          <button
            className="ai-header-btn"
            onClick={onCollapse}
            data-tip={t('narrPaneClose')}
            aria-label={t('narrPaneClose')}
          >
            <IconSidebarCollapse size={15} />
          </button>
        </div>
      </div>
      {rows.length > 0 && (
        <ScriptTools
          playing={playing != null}
          canListen={view?.audioMs != null}
          staleCount={staleCount}
          working={working}
          canWrite={canWrite}
          onListen={() => (playing == null ? void listen() : stop())}
          onVoice={() => void narration.voice([slideIndex])}
          onRewrite={(kind) => void narration.rewrite(kind)}
        />
      )}
      {busy && (
        <div className="narr-busy" role="status">
          <span>
            {busy.kind === 'voice'
              ? t('narrVoicing', { slide: busy.slide, slides: busy.slides })
              : busy.kind === 'write'
                ? t('narrWriting', { done: busy.done, total: busy.total })
                : t('narrRewriting')}
          </span>
          <button onClick={narration.cancel}>{t('paneCancel')}</button>
        </div>
      )}
      <div className="comments-list narr-list">
        {rows.length === 0 ? (
          <div className="comments-empty">
            <p>{t('narrEmpty')}</p>
            <p className="comments-empty-sub">{t('narrEmptySub')}</p>
          </div>
        ) : (
          rows.map((r, i) => (
            <ScriptSentence
              key={i}
              n={i + 1}
              text={r.text}
              on={on === i}
              stale={r.stale !== false}
              playing={playing === i}
              working={working}
              startMs={r.startMs}
              onPick={() => pick(i)}
              onText={(text) => patch(i, { text })}
              onCommit={() => commit(rowsRef.current)}
              link={
                r.sourceId ? (
                  <span className="narr-chip">
                    <button
                      disabled={working}
                      data-tip={t('narrActionTip')}
                      onClick={(e) => {
                        e.stopPropagation()
                        commit(
                          rows.map((x, k) =>
                            k === i
                              ? {
                                  ...x,
                                  action: x.action === 'highlight' ? 'appear' : 'highlight',
                                }
                              : x,
                          ),
                        )
                      }}
                    >
                      {[r, ...(r.also ?? [])]
                        .map((x) => x.targetName || nameOf(x.sourceId!))
                        .join(' + ')}{' '}
                      · {t(r.action === 'highlight' ? 'narrHighlight' : 'narrAppear')}
                    </button>
                    <button
                      disabled={working}
                      aria-label={t('narrUnlink')}
                      data-tip={t('narrUnlink')}
                      onClick={(e) => {
                        e.stopPropagation()
                        commit(
                          rows.map((x, k) =>
                            k === i
                              ? {
                                  ...x,
                                  sourceId: undefined,
                                  paragraph: undefined,
                                  action: undefined,
                                  also: undefined,
                                }
                              : x,
                          ),
                        )
                      }}
                    >
                      ×
                    </button>
                  </span>
                ) : (
                  on === i && <span className="narr-hint">{t('narrLinkHint')}</span>
                )
              }
            >
              <input
                value={r.say ?? ''}
                placeholder={t('narrSayPlaceholder')}
                aria-label={t('narrSay')}
                disabled={working}
                onChange={(e) => patch(i, { say: e.target.value })}
                onKeyDown={(e) => e.key === 'Enter' && e.currentTarget.blur()}
                onBlur={() => commit(rowsRef.current)}
              />
              {r.stale === false && r.startMs != null && (
                <button
                  disabled={working}
                  data-tip={t('narrListenFrom')}
                  aria-label={t('narrListenFrom')}
                  onClick={() => void listen(r.startMs)}
                >
                  ▶
                </button>
              )}
              <button
                disabled={working || view?.audioMs == null}
                data-tip={t('narrRevoice')}
                aria-label={t('narrRevoice')}
                onClick={() => void narration.voice([slideIndex], [i])}
              >
                ↻
              </button>
              <button
                disabled={working}
                data-tip={t('narrDelete')}
                aria-label={t('narrDelete')}
                onClick={(e) => {
                  e.stopPropagation()
                  setOn(null)
                  commit(rows.filter((_, k) => k !== i))
                }}
              >
                ✕
              </button>
            </ScriptSentence>
          ))
        )}
        <div className="narr-add">
          <button
            disabled={working}
            onClick={() => {
              setRows([...rows, { text: '' }])
              setOn(rows.length)
              selKey.current = selectedIds.join(',')
            }}
          >
            ＋ {t('narrAdd')}
          </button>
          <button disabled={working || !canWrite} onClick={onWrite}>
            {t('narrWrite')}
          </button>
        </div>
      </div>
      <div className="narr-foot">
        <span>{t('narrPageTime', { time: clock(pageMs) })}</span>
        <span>
          {t('narrTotalTime', { time: clock(totalMs) })}
          {narrationTarget() > 0 &&
            ` / ${t('narrTarget', { time: clock(narrationTarget() * 60_000) })}`}
        </span>
      </div>
    </aside>
  )
}
