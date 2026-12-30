/**
 * The lines a short film speaks, scene by scene, beside its player: reword a line, name the
 * word its caption brings out, add or drop lines, listen from a line, voice what changed.
 */
import React, { useState } from 'react'
import { FILM_LINE_CHARS, FILM_SCENE_LINES } from '@genoffice/pipelines/slides/film-prompts'
import { ScriptSentence, ScriptTools } from './ScriptRows'
import { VoicePicker } from './VoicePicker'
import type { Film } from '../film/generate'
import { useI18n } from '../i18n/locale'
import type { RewriteKind } from '../narration/generate'
import { clock } from '../narration/prefs'
import type { NarrationState } from '../narration/use-narration'

export interface FilmLineDraft {
  say: string
  mark?: string
}

export const filmLines = (film: Film): FilmLineDraft[][] =>
  film.storyboard.scenes.map((s) => s.lines.map((l) => ({ ...l })))

/** Whether the film would be spoken differently: a line reads otherwise, or another voice is picked. */
export function filmLinesDue(
  film: Film,
  rows: FilmLineDraft[][],
  voice: { voice: string; speed: number },
): boolean {
  const kept = rows.map((scene) =>
    scene.filter((r) => r.say.trim()).map((r) => [r.say.trim(), r.mark?.trim() ?? '']),
  )
  const was = film.storyboard.scenes.map((s) => s.lines.map((l) => [l.say, l.mark ?? '']))
  return (
    JSON.stringify(kept) !== JSON.stringify(was) ||
    film.speaker.voice !== voice.voice ||
    film.speaker.speed !== voice.speed
  )
}

/**
 * Which line of the film each row still is, scene by scene. As many rows as can are kept in
 * the film's order, so a line dropped or reworded before another does not make that one new.
 */
export function filmLinesKept(film: Film, rows: FilmLineDraft[][]): (number | null)[][] {
  return rows.map((scene, s) => {
    const was = film.storyboard.scenes[s]?.lines ?? []
    const same = (r: FilmLineDraft, w: (typeof was)[number]): boolean =>
      w.say === r.say.trim() && (w.mark ?? '') === (r.mark?.trim() ?? '')
    // most[i][j]: how many of the rows from i on are lines of the film from j on
    const most = scene.map(() => was.map(() => 0))
    const at = (i: number, j: number): number => most[i]?.[j] ?? 0
    for (let i = scene.length - 1; i >= 0; i--)
      for (let j = was.length - 1; j >= 0; j--)
        most[i]![j] = same(scene[i]!, was[j]!)
          ? 1 + at(i + 1, j + 1)
          : Math.max(at(i + 1, j), at(i, j + 1))
    const kept: (number | null)[] = scene.map(() => null)
    for (let i = 0, j = 0; i < scene.length && j < was.length;) {
      if (same(scene[i]!, was[j]!)) kept[i++] = j++
      else if (at(i + 1, j) >= at(i, j + 1)) i++
      else j++
    }
    return kept
  })
}

export function FilmScript({
  film,
  rows,
  at,
  playing,
  ready,
  working,
  canWrite,
  narration,
  onRows,
  onListen,
  onVoice,
  onRewrite,
}: {
  film: Film
  /** The lines as edited here, a list for each scene of the film */
  rows: FilmLineDraft[][]
  /** Where the player is, in seconds */
  at: number
  playing: boolean
  ready: boolean
  working: boolean
  canWrite: boolean
  narration: NarrationState
  onRows: (rows: FilmLineDraft[][]) => void
  /** Plays from the given second; with none, plays on or stops */
  onListen: (from?: number) => void
  onVoice: () => void
  onRewrite: (kind: RewriteKind) => void
}) {
  const { t } = useI18n()
  const [on, setOn] = useState<string | null>(null)
  const revoiced =
    film.speaker.voice !== narration.prefs.voice || film.speaker.speed !== narration.prefs.speed
  const still = filmLinesKept(film, rows)
  const stale = (s: number, l: number): boolean => revoiced || still[s]![l] == null
  const patch = (s: number, l: number, p: Partial<FilmLineDraft>): void =>
    onRows(rows.map((scene, i) => (i === s ? scene.map((r, k) => (k === l ? { ...r, ...p } : r)) : scene))) // prettier-ignore
  // a line emptied counts as one dropped, as it is when the film is voiced
  let due = 0
  rows.forEach((scene, s) => {
    const said = scene.filter((r) => r.say.trim())
    due += scene.filter((r, l) => r.say.trim() && stale(s, l)).length
    due += Math.max(0, film.storyboard.scenes[s]!.lines.length - said.length)
  })
  if (!due && filmLinesDue(film, rows, narration.prefs)) due = 1
  let n = 0
  return (
    <aside className="film-script">
      <VoicePicker narration={narration} />
      <ScriptTools
        playing={playing}
        canListen={ready}
        staleCount={due}
        working={working}
        canWrite={canWrite}
        onListen={() => onListen()}
        onVoice={onVoice}
        onRewrite={onRewrite}
      />
      <div className="narr-list film-script-list">
        {rows.map((scene, s) => {
          const timed = film.plan.scenes[s]
          return (
            <section key={s} className="film-scene">
              <div className="film-scene-head">
                <span>{t('filmSceneN', { n: s + 1 })}</span>
                {timed && <span className="narr-time">{clock(timed.start * 1000)}</span>}
                <span className="narr-meta-gap" />
                <button
                  disabled={working || scene.length >= FILM_SCENE_LINES}
                  data-tip={t('narrAdd')}
                  aria-label={t('narrAdd')}
                  onClick={() => {
                    onRows(rows.map((x, i) => (i === s ? [...x, { say: '' }] : x)))
                    setOn(`${s}.${scene.length}`)
                  }}
                >
                  ＋
                </button>
              </div>
              {scene.map((r, l) => {
                const key = `${s}.${l}`
                const old = stale(s, l)
                const line = old ? undefined : timed?.lines[still[s]![l]!]
                return (
                  <ScriptSentence
                    key={key}
                    n={++n}
                    text={r.say}
                    on={on === key}
                    stale={old}
                    playing={!!line && at >= line.start && at < line.end}
                    working={working}
                    startMs={line ? line.start * 1000 : undefined}
                    maxLength={FILM_LINE_CHARS}
                    onPick={() => setOn(key)}
                    onText={(say) => patch(s, l, { say })}
                    onCommit={() => undefined}
                  >
                    <input
                      value={r.mark ?? ''}
                      placeholder={t('filmMarkPlaceholder')}
                      aria-label={t('filmMarkPlaceholder')}
                      disabled={working}
                      onChange={(e) => patch(s, l, { mark: e.target.value })}
                      onKeyDown={(e) => e.key === 'Enter' && e.currentTarget.blur()}
                    />
                    {line && (
                      <button
                        disabled={working || !ready}
                        data-tip={t('narrListenFrom')}
                        aria-label={t('narrListenFrom')}
                        onClick={() => onListen(line.start)}
                      >
                        ▶
                      </button>
                    )}
                    <button
                      disabled={working}
                      data-tip={t('narrDelete')}
                      aria-label={t('narrDelete')}
                      onClick={(e) => {
                        e.stopPropagation()
                        setOn(null)
                        onRows(rows.map((x, i) => (i === s ? x.filter((_, k) => k !== l) : x)))
                      }}
                    >
                      ✕
                    </button>
                  </ScriptSentence>
                )
              })}
            </section>
          )
        })}
      </div>
    </aside>
  )
}
