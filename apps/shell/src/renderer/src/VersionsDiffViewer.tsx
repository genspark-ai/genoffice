import { useEffect, useMemo, useRef, useState } from 'react'
import type { DocVersion } from '@genoffice/doc-versioning'
import type { DiffLine, DiffWord, TextDiff } from '@genoffice/doc-diff'
import type { TFunc } from './locale'
import { versionOptionLabel } from './versions-source'

/**
 * Full-featured diff viewer (parity with the docs pane's DiffViewer that the
 * unified panel replaced): unified/split modes, in-diff search with match
 * highlighting and navigation, checkpoint selectors + swap for the
 * version-vs-version modal, per-hunk stats/collapse, dual line numbers and
 * truncated/identical states. Works for every file type the one panel serves.
 */

type DiffViewMode = 'unified' | 'split'
interface MatchRange {
  start: number
  end: number
}

function findRanges(text: string, query: string): MatchRange[] {
  if (!query) return []
  const out: MatchRange[] = []
  const lower = text.toLowerCase()
  const q = query.toLowerCase()
  let idx = lower.indexOf(q)
  while (idx !== -1) {
    out.push({ start: idx, end: idx + q.length })
    idx = lower.indexOf(q, idx + q.length)
  }
  return out
}

export function VersionsDiffViewer({
  diff,
  loading,
  t,
  versions,
  fromOid,
  toOid,
  onCheckpointChange,
  onSwapCheckpoints,
  dateLocale,
}: {
  diff: TextDiff | null
  loading: boolean
  t: TFunc
  versions?: DocVersion[]
  fromOid?: string
  toOid?: string
  onCheckpointChange?: (side: 'from' | 'to', oid: string) => void
  onSwapCheckpoints?: () => void
  dateLocale?: string
}) {
  const [mode, setMode] = useState<DiffViewMode>('unified')
  const [collapsed, setCollapsed] = useState<Set<number>>(new Set())
  const [searchOpen, setSearchOpen] = useState(false)
  const [query, setQuery] = useState('')
  const [matchIndex, setMatchIndex] = useState(0)
  const searchInputRef = useRef<HTMLInputElement>(null)
  const contentRef = useRef<HTMLDivElement>(null)

  const matches = useMemo(() => {
    if (!query || !diff || diff.equal || diff.truncated) return []
    const out: Array<{ hunk: number; line: number; ranges: MatchRange[] }> = []
    diff.hunks.forEach((hunk, hi) => {
      hunk.lines.forEach((line, li) => {
        const ranges = findRanges(line.text, query)
        if (ranges.length > 0) out.push({ hunk: hi, line: li, ranges })
      })
    })
    return out
  }, [diff, query])

  useEffect(() => {
    setMatchIndex(0)
  }, [query, diff])
  // a new diff starts collapsed state fresh
  useEffect(() => {
    setCollapsed(new Set())
  }, [diff])
  useEffect(() => {
    if (matches.length === 0) return
    const current = matches[matchIndex]
    if (!current) return
    setCollapsed((prev) => {
      if (!prev.has(current.hunk)) return prev
      const next = new Set(prev)
      next.delete(current.hunk)
      return next
    })
  }, [matches, matchIndex])

  const jumpToMatch = (index: number): void => {
    if (matches.length === 0) return
    const clamped = ((index % matches.length) + matches.length) % matches.length
    setMatchIndex(clamped)
    requestAnimationFrame(() => {
      const root = contentRef.current
      if (!root) return
      const el = root.querySelector<HTMLElement>(
        `[data-diff-match="${matches[clamped]!.hunk}:${matches[clamped]!.line}"]`,
      )
      el?.scrollIntoView({ block: 'center', behavior: 'smooth' })
    })
  }

  const toggleHunk = (index: number): void => {
    setCollapsed((prev) => {
      const next = new Set(prev)
      if (next.has(index)) next.delete(index)
      else next.add(index)
      return next
    })
  }

  if (loading) return <div className="sv-empty">{t('versionsLoading')}</div>
  if (!diff) return <div className="sv-empty">{t('versionsDiffUnavailable')}</div>

  const fromVersion = versions?.find((v) => v.oid === fromOid)
  const toVersion = versions?.find((v) => v.oid === toOid)
  const totalHunks = diff.hunks.length

  return (
    <div className="sv-diff-root">
      <div className="sv-diff-toolbar">
        <div className="sv-diff-mode-switch">
          <button
            type="button"
            className={`sv-diff-mode-btn ${mode === 'unified' ? 'sv-diff-mode-btn-active' : ''}`}
            onClick={() => setMode('unified')}
          >
            {t('versionsDiffModeUnified')}
          </button>
          <button
            type="button"
            className={`sv-diff-mode-btn ${mode === 'split' ? 'sv-diff-mode-btn-active' : ''}`}
            onClick={() => setMode('split')}
          >
            {t('versionsDiffModeSplit')}
          </button>
        </div>

        {mode === 'split' && versions && versions.length > 1 && (
          <div className="sv-diff-checkpoints">
            <select
              className="sv-diff-checkpoint-select"
              value={fromOid ?? ''}
              onChange={(e) => onCheckpointChange?.('from', e.target.value)}
              aria-label={t('versionsDiffCheckpointLeft')}
            >
              {versions.map((v) => (
                <option key={v.oid} value={v.oid}>
                  {versionOptionLabel(t, v, dateLocale)}
                </option>
              ))}
            </select>
            <button
              type="button"
              className="sv-diff-swap-btn"
              onClick={onSwapCheckpoints}
              aria-label={t('versionsDiffSwap')}
            >
              ⇄
            </button>
            <select
              className="sv-diff-checkpoint-select"
              value={toOid ?? ''}
              onChange={(e) => onCheckpointChange?.('to', e.target.value)}
              aria-label={t('versionsDiffCheckpointRight')}
            >
              {versions.map((v) => (
                <option key={v.oid} value={v.oid}>
                  {versionOptionLabel(t, v, dateLocale)}
                </option>
              ))}
            </select>
          </div>
        )}

        <div className="sv-diff-stats">
          <span className="sv-diff-stat-add">+{diff.addedCount}</span>
          <span className="sv-diff-stat-del">−{diff.removedCount}</span>
          <span className="sv-diff-stat-hunks">
            {totalHunks} {totalHunks === 1 ? t('versionsDiffHunkOne') : t('versionsDiffHunkMany')}
          </span>
        </div>

        <button
          type="button"
          className={`sv-diff-search-toggle ${searchOpen ? 'sv-diff-search-toggle-active' : ''}`}
          onClick={() => {
            setSearchOpen((open) => {
              if (!open) requestAnimationFrame(() => searchInputRef.current?.focus())
              return !open
            })
          }}
          aria-label={t('versionsDiffSearchTip')}
          title={t('versionsDiffSearchTip')}
        >
          🔍
        </button>
      </div>

      {searchOpen && (
        <div className="sv-diff-search-bar">
          <input
            ref={searchInputRef}
            className="sv-diff-search-input"
            type="text"
            value={query}
            placeholder={t('versionsDiffSearchPlaceholder')}
            onChange={(e) => setQuery(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter') {
                e.preventDefault()
                jumpToMatch(e.shiftKey ? matchIndex - 1 : matchIndex + 1)
              } else if (e.key === 'Escape') {
                setSearchOpen(false)
              }
            }}
          />
          <span className="sv-diff-search-count">
            {query
              ? matches.length === 0
                ? t('versionsDiffSearchNoMatch')
                : `${matchIndex + 1}/${matches.length}`
              : ''}
          </span>
          <button
            type="button"
            className="sv-diff-search-nav"
            onClick={() => jumpToMatch(matchIndex - 1)}
            disabled={matches.length === 0}
            aria-label={t('versionsDiffSearchPrev')}
          >
            ▲
          </button>
          <button
            type="button"
            className="sv-diff-search-nav"
            onClick={() => jumpToMatch(matchIndex + 1)}
            disabled={matches.length === 0}
            aria-label={t('versionsDiffSearchNext')}
          >
            ▼
          </button>
        </div>
      )}

      {mode === 'split' && (fromVersion || toVersion) && (
        <div className="sv-diff-split-labels">
          <span className="sv-diff-split-label-left">
            {fromVersion ? versionOptionLabel(t, fromVersion, dateLocale) : '?'}
          </span>
          <span className="sv-diff-split-label-right">
            {toVersion ? versionOptionLabel(t, toVersion, dateLocale) : '?'}
          </span>
        </div>
      )}

      <div className="sv-diff-content" ref={contentRef}>
        {diff.equal ? (
          <div className="sv-empty">
            {diff.contentChanged === true
              ? t('versionsDiffContentChanged')
              : t('versionsDiffIdentical')}
          </div>
        ) : diff.truncated ? (
          <div className="sv-empty">
            {t('versionsDiffTruncated')
              .replace('{removed}', String(diff.removedCount))
              .replace('{added}', String(diff.addedCount))}
          </div>
        ) : mode === 'unified' ? (
          <div className="sv-diff-viewer">
            {diff.hunks.map((hunk, hi) => (
              <HunkView
                key={hi}
                hunk={hunk}
                collapsed={collapsed.has(hi)}
                onToggle={() => toggleHunk(hi)}
                query={query}
                matchLine={matches[matchIndex]?.hunk === hi ? matches[matchIndex]!.line : -1}
                hasMatch={query.length > 0}
                hunkIndex={hi}
                split={false}
                t={t}
              />
            ))}
          </div>
        ) : (
          <div className="sv-diff-viewer sv-diff-viewer-split">
            {diff.hunks.map((hunk, hi) => (
              <HunkView
                key={hi}
                hunk={hunk}
                collapsed={collapsed.has(hi)}
                onToggle={() => toggleHunk(hi)}
                query={query}
                matchLine={matches[matchIndex]?.hunk === hi ? matches[matchIndex]!.line : -1}
                hasMatch={query.length > 0}
                hunkIndex={hi}
                split
                t={t}
              />
            ))}
          </div>
        )}
      </div>
    </div>
  )
}

function HunkView({
  hunk,
  collapsed,
  onToggle,
  query,
  matchLine,
  hasMatch,
  hunkIndex,
  split,
  t,
}: {
  hunk: TextDiff['hunks'][number]
  collapsed: boolean
  onToggle: () => void
  query: string
  matchLine: number
  hasMatch: boolean
  hunkIndex: number
  split: boolean
  t: TFunc
}) {
  const added = hunk.lines.filter((l) => l.kind === 'add').length
  const removed = hunk.lines.filter((l) => l.kind === 'del').length
  const rows: Array<{ left: DiffLine | null; right: DiffLine | null }> = []
  if (split) {
    for (const line of hunk.lines) {
      if (line.kind === 'same') rows.push({ left: line, right: line })
      else if (line.kind === 'del') rows.push({ left: line, right: null })
      else rows.push({ left: null, right: line })
    }
  }
  return (
    <div className={`sv-hunk${collapsed ? ' sv-hunk-collapsed' : ''}`}>
      <div className="sv-hunk-head" onClick={onToggle} role="button" tabIndex={0}>
        <span className="sv-diff-hunk-toggle">{collapsed ? '▶' : '▼'}</span>
        <span className="sv-hunk-range">
          @@ -{hunk.oldStart},{hunk.oldLines} +{hunk.newStart},{hunk.newLines} @@
        </span>
        <span className="sv-diff-hunk-stats">
          {added > 0 && <span className="sv-diff-stat-add">+{added}</span>}
          {removed > 0 && <span className="sv-diff-stat-del">−{removed}</span>}
        </span>
      </div>
      {!collapsed &&
        (split ? (
          <div className="sv-diff-split-body">
            {rows.map((row, ri) => (
              <div
                key={ri}
                className="sv-diff-split-row"
                data-diff-match={ri === matchLine ? `${hunkIndex}:${ri}` : undefined}
              >
                <div
                  className={`sv-diff-split-cell${row.left?.kind === 'del' ? ' sv-line-del' : ''}`}
                >
                  {row.left && (
                    <LineView
                      line={row.left}
                      showMarker={false}
                      query={hasMatch ? query : ''}
                      isCurrentMatch={ri === matchLine}
                    />
                  )}
                </div>
                <div
                  className={`sv-diff-split-cell${row.right?.kind === 'add' ? ' sv-line-add' : ''}`}
                >
                  {row.right && (
                    <LineView
                      line={row.right}
                      showMarker={false}
                      query={hasMatch ? query : ''}
                      isCurrentMatch={ri === matchLine}
                    />
                  )}
                </div>
              </div>
            ))}
          </div>
        ) : (
          hunk.lines.map((line, li) => (
            <div key={li} data-diff-match={li === matchLine ? `${hunkIndex}:${li}` : undefined}>
              <LineView
                line={line}
                query={hasMatch ? query : ''}
                isCurrentMatch={li === matchLine}
              />
            </div>
          ))
        ))}
      {collapsed && (
        <div className="sv-diff-hunk-preview">
          … {added > 0 ? `+${added} ` : ''}
          {removed > 0 ? `−${removed} ` : ''}
          {hunk.lines.length - added - removed} {t('versionsDiffUnchanged')}
        </div>
      )}
    </div>
  )
}

function LineView({
  line,
  showMarker = true,
  query = '',
  isCurrentMatch = false,
}: {
  line: DiffLine
  showMarker?: boolean
  query?: string
  isCurrentMatch?: boolean
}) {
  const marker = line.kind === 'add' ? '+' : line.kind === 'del' ? '−' : ' '
  const segments = useMemo(() => {
    if (!query) return null
    const ranges = findRanges(line.text, query)
    if (ranges.length === 0) return null
    const out: Array<{ text: string; match: boolean }> = []
    let cursor = 0
    for (const r of ranges) {
      if (r.start > cursor) out.push({ text: line.text.slice(cursor, r.start), match: false })
      out.push({ text: line.text.slice(r.start, r.end), match: true })
      cursor = r.end
    }
    if (cursor < line.text.length) out.push({ text: line.text.slice(cursor), match: false })
    return out
  }, [line.text, query])
  const renderWords = (words: DiffWord[]) =>
    words.map((w, wi) => (
      <span key={wi} className={w.kind !== 'same' ? `sv-word-${w.kind}` : undefined}>
        {w.text}
      </span>
    ))
  return (
    <div
      className={`sv-line sv-line-${line.kind}${isCurrentMatch ? ' sv-line-current-match' : ''}`}
    >
      <span className="sv-line-no">{line.oldLine ?? ''}</span>
      <span className="sv-line-no sv-line-no-new">{line.newLine ?? ''}</span>
      {showMarker && <span className="sv-line-marker">{marker}</span>}
      <span className="sv-line-text">
        {segments
          ? segments.map((seg, si) =>
              seg.match ? (
                <mark key={si} className="sv-diff-search-hit">
                  {seg.text}
                </mark>
              ) : (
                <span key={si}>{seg.text}</span>
              ),
            )
          : line.words
            ? renderWords(line.words)
            : line.text}
      </span>
    </div>
  )
}
