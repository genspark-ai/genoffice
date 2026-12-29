import { useCallback, useEffect, useRef, useState } from 'react'
import type { DocVersion } from '@genoffice/doc-versioning'
import type { TextDiff } from '@genoffice/doc-diff'
// type-only import: pulls the window.genofficeVersions declaration into this
// program (declare global lives in the shared module)
import type {
  ShellVersionsApi,
  VersionsDrawerState,
  VersionsStatus,
  VersionsBufferStats,
  VersionsGitInfo,
} from '../../shared/versions-api'
import { useI18n } from './locale'
import { versionSourceLabel, versionStamp, versionTitleName } from './versions-source'
import { VersionsDiffViewer } from './VersionsDiffViewer'
import './versions-panel.css'

/**
 * Versions drawer — the ONE versions panel of the suite (2026-12-24
 * unification): the full-featured history of the ACTIVE tab's document for
 * every file type, in the shell chrome beside the editor. The docs app's
 * internal pane is gone; its entry points open this drawer.
 *
 * Reactivity (the 2026-12-24 bug fix): main broadcasts `versions:changed`
 * the moment any app commits, and a 3s status/buffer poll catches what a
 * missed broadcast would — the panel never needs a click or a tab switch to
 * stay true. Commit, restore, mirror and diff all work here for every
 * format; the live editor buffer (dirty flag, +N/−N, commit of unsaved
 * edits) arrives through the buffer bridge where the app answers it.
 */

const SOURCE_COLOR: Record<string, string> = {
  // the panel's Commit button (blue), a persisted save (green), autosave
  // (green — automatic save), AI (amber), convert/restore/base (neutral/green)
  commit: 'var(--accent, #0969da)',
  manual: 'var(--success, #22863a)',
  autosave: 'var(--success, #22863a)',
  ai: 'var(--warning, #bf8700)',
  convert: 'var(--text-dim)',
  restore: 'var(--success, #22863a)',
  base: 'var(--text-dim)',
}

const baseName = (path: string): string => path.split(/[\\/]/).pop() ?? path

export function VersionsDrawer() {
  const { t, dateLocale } = useI18n()
  const api: ShellVersionsApi = window.genofficeVersions
  const [state, setState] = useState<VersionsDrawerState | null>(null)
  const [versions, setVersions] = useState<DocVersion[]>([])
  const [loading, setLoading] = useState(false)
  const [status, setStatus] = useState<VersionsStatus | null>(null)
  const [buffer, setBuffer] = useState<VersionsBufferStats | null>(null)
  const [mirrorEnabled, setMirrorEnabled] = useState(false)
  const [commitMessage, setCommitMessage] = useState('')
  const [committing, setCommitting] = useState(false)
  const [restoring, setRestoring] = useState(false)
  const [deleteId, setDeleteId] = useState<string | null>(null)
  const [deleting, setDeleting] = useState(false)
  const [exporting, setExporting] = useState(false)
  const [gitInfo, setGitInfo] = useState<VersionsGitInfo | null>(null)
  const [gitBusy, setGitBusy] = useState(false)
  const [gitAuth, setGitAuth] = useState<{ reqId: string; url: string } | null>(null)
  const [gitUser, setGitUser] = useState('')
  const [gitToken, setGitToken] = useState('')
  const [previewOid, setPreviewOid] = useState<string | null>(null)
  const [previewState, setPreviewState] = useState<
    'loading' | 'ready' | 'empty' | 'content' | 'error' | null
  >(null)
  const [previewDiff, setPreviewDiff] = useState<TextDiff | null>(null)
  // version pairs are immutable content: the preview cache lives until the
  // document changes (oid pairs never repeat content)
  const previewCacheRef = useRef(new Map<string, TextDiff | null>())
  const previewReqRef = useRef(0)
  const [notice, setNotice] = useState<string | null>(null)
  const [confirmId, setConfirmId] = useState<string | null>(null)
  const [first, setFirst] = useState<DocVersion | null>(null)
  const [second, setSecond] = useState<DocVersion | null>(null)
  const [diff, setDiff] = useState<TextDiff | null>(null)
  const [diffLoading, setDiffLoading] = useState(false)
  const [diffOpen, setDiffOpen] = useState(false)
  // CHANGES-section diff (HEAD → live buffer or disk), the docs pane's buffer
  // diff: opened from the +N/−N line or its Diff button
  const [changesDiff, setChangesDiff] = useState<TextDiff | null>(null)
  const [changesDiffLoading, setChangesDiffLoading] = useState(false)
  const [changesDiffOpen, setChangesDiffOpen] = useState(false)

  // Diff modals live in the shell chrome, underneath the native editor
  // WebContentsViews; hide the active editor view while a modal is open so
  // the modal is actually visible (otherwise only the dimmed drawer shows).
  const modalOpen = state?.open === true && (diffOpen || changesDiffOpen)
  useEffect(() => {
    api.setModal(modalOpen)
  }, [api, modalOpen])
  useEffect(() => {
    return () => api.setModal(false)
  }, [api])

  // drawer state: initial pull + every main-driven change (toggle from the
  // tab button or the tab menu, tab switch, close button)
  useEffect(() => {
    void api
      .state()
      .then(setState)
      .catch(() => undefined)
    return api.onStateChanged(setState)
  }, [api])

  const path = state?.open ? state.path : null
  const pathRef = useRef<string | null>(path)
  pathRef.current = path

  // request-order guard: a list fetch started before a commit can resolve
  // after the broadcast refresh triggered by that commit and would overwrite
  // the fresh list with the stale (pre-commit) one — drop out-of-order answers
  const listReqRef = useRef(0)

  const refreshList = useCallback(
    (p: string | null) => {
      if (!p) {
        listReqRef.current += 1
        setVersions([])
        // a fetch for the previous document may have left loading=true: its
        // cleanup marks it stale, so it will never clear the flag itself
        setLoading(false)
        return
      }
      const req = ++listReqRef.current
      let alive = true
      setLoading(true)
      const accept = (): boolean => alive && req === listReqRef.current && pathRef.current === p
      void api
        .list(p)
        .then((vs) => {
          if (accept()) setVersions(vs)
        })
        .catch(() => {
          if (accept()) setVersions([])
        })
        .finally(() => {
          if (accept()) setLoading(false)
        })
      return () => {
        alive = false
      }
    },
    [api],
  )

  // switching documents: clear the previous document's list/status/stats
  // immediately so the panel never shows (or acts on) another file's history
  // while the new list is still loading
  useEffect(() => {
    setVersions([])
    setStatus(null)
    setBuffer(null)
    setConfirmId(null)
    setDeleteId(null)
    setPreviewOid(null)
    setPreviewState(null)
    setPreviewDiff(null)
    previewCacheRef.current.clear()
    setGitInfo(null)
    setGitAuth(null)
    setGitUser('')
    setGitToken('')
    setFirst(null)
    setSecond(null)
    setDiffOpen(false)
    setChangesDiffOpen(false)
    setDiff(null)
    setChangesDiff(null)
    setNotice(null)
  }, [path])

  // repaint the list whenever the drawer opens or follows another document
  useEffect(() => {
    return refreshList(path)
  }, [api, path, state?.rev, refreshList])

  // pull status + buffer immediately (after a commit/restore, and on the
  // commit broadcast) so the panel never sits stale waiting for the next tick
  const refreshLive = useCallback(
    (p: string | null) => {
      if (!p) return
      const apply = (fn: () => void): void => {
        if (pathRef.current === p) fn()
      }
      void api
        .status(p)
        .then((s) => apply(() => setStatus(s.ok ? s : null)))
        .catch(() => undefined)
      void api
        .bufferStats(p)
        .then((b) => apply(() => setBuffer(b)))
        .catch(() => undefined)
    },
    [api],
  )

  // a commit landed (any app, same process): repaint when it is our document
  useEffect(() => {
    return api.onChanged((info) => {
      if (info.path === path) {
        void refreshList(path)
        refreshLive(path)
      }
    })
  }, [api, path, refreshList, refreshLive])

  // 3s poll: disk-vs-HEAD status + live-buffer stats; a HEAD move the poll
  // catches without a broadcast re-fetches the list (BH-V pattern from docs)
  const versionsHeadRef = useRef<string | null>(null)
  useEffect(() => {
    versionsHeadRef.current = versions.length > 0 ? versions[0]!.oid : null
  }, [versions])
  useEffect(() => {
    if (!path) return
    let alive = true
    // self-throttled: a tick that is still in flight (a slow status or a
    // bridge timeout) must not stack up behind the 3-4s interval — stacked
    // ticks flooded the IPC queue and froze the chrome (user report)
    let inFlight = false
    const tick = async () => {
      if (!alive || inFlight) return
      inFlight = true
      try {
        const st = await api.status(path)
        if (alive && pathRef.current === path) {
          setStatus(st.ok ? st : null)
          if (st.ok && st.headOid && st.headOid !== versionsHeadRef.current) {
            void refreshList(path)
          }
        }
      } catch {
        /* the next tick retries */
      }
      try {
        const bs = await api.bufferStats(path)
        if (alive && pathRef.current === path) setBuffer(bs)
      } catch {
        if (alive && pathRef.current === path) setBuffer(null)
      } finally {
        inFlight = false
      }
    }
    void tick()
    // 1s after the bridge stopped doing work on the poll path (stats are now a
    // cheap dirty flag + live text, cached head text, diff results memoized):
    // edits, restores and external disk changes show up within a second
    const timer = setInterval(() => void tick(), 1000)
    return () => {
      alive = false
      clearInterval(timer)
    }
  }, [api, path, refreshList])

  // external-git state of the open document (design 2026-12-25, round 5):
  // repo root, remotes and mirror branches for the sync row
  useEffect(() => {
    if (!path) {
      setGitInfo(null)
      return
    }
    let alive = true
    void api
      .gitInfo(path)
      .then((info) => {
        if (alive && pathRef.current === path) setGitInfo(info)
      })
      .catch(() => {
        if (alive && pathRef.current === path) setGitInfo(null)
      })
    return () => {
      alive = false
    }
  }, [api, path, state?.rev])

  // credential prompts arrive from main while a sync waits for the answer
  useEffect(() => {
    return api.onGitAuthRequest((req) => setGitAuth(req))
  }, [api])

  // mirror setting follows the open document's store
  useEffect(() => {
    if (!path) return
    void api
      .mirrorGet()
      .then(setMirrorEnabled)
      .catch(() => undefined)
  }, [api, path])

  // a version list that shrinks (pruned elsewhere) can leave the confirm or
  // selected diff pair pointing at oids that no longer exist
  useEffect(() => {
    if (confirmId && !versions.some((v) => v.oid === confirmId)) setConfirmId(null)
    if (deleteId && !versions.some((v) => v.oid === deleteId)) setDeleteId(null)
    if (first && !versions.some((v) => v.oid === first.oid)) setFirst(null)
    if (second && !versions.some((v) => v.oid === second.oid)) setSecond(null)
  }, [versions, confirmId, deleteId, first, second])

  const openDiff = useCallback(
    async (a: DocVersion, b: DocVersion) => {
      if (!path) return
      setDiffOpen(true)
      setDiffLoading(true)
      setDiff(null)
      try {
        const d = await api.diff(path, a.oid, b.oid)
        if (pathRef.current === path) setDiff(d)
      } catch {
        if (pathRef.current === path) setDiff(null)
      } finally {
        setDiffLoading(false)
      }
    },
    [api, path],
  )

  const clickVersion = (v: DocVersion): void => {
    if (!first) {
      setFirst(v)
      return
    }
    if (first.oid === v.oid) {
      setFirst(null)
      return
    }
    setSecond(v)
    void openDiff(first, v)
  }

  const closeDiff = (): void => {
    setDiffOpen(false)
    // old docs pane parity: closing the version diff clears the selection so
    // the next click starts a fresh "from" checkpoint
    setFirst(null)
    setSecond(null)
  }

  const changeCheckpoint = (side: 'from' | 'to', oid: string): void => {
    const version = versions.find((v) => v.oid === oid)
    if (!version) return
    const nextFrom = side === 'from' ? version : first
    const nextTo = side === 'to' ? version : second
    if (!nextFrom || !nextTo) return
    setFirst(nextFrom)
    setSecond(nextTo)
    void openDiff(nextFrom, nextTo)
  }

  const swapCheckpoints = (): void => {
    if (!first || !second) return
    const from = second
    const to = first
    setFirst(from)
    setSecond(to)
    void openDiff(from, to)
  }

  useEffect(() => {
    if (!diffOpen && !changesDiffOpen) return
    const onKey = (e: KeyboardEvent): void => {
      if (e.key !== 'Escape') return
      if (diffOpen) {
        setDiffOpen(false)
        setFirst(null)
        setSecond(null)
      }
      if (changesDiffOpen) setChangesDiffOpen(false)
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [diffOpen, changesDiffOpen])

  /** Open the CHANGES diff: HEAD against the live buffer when the app
   *  answers the bridge and the buffer is what changed, against the disk
   *  file otherwise — the modal must show the difference the line counted. */
  const openChangesDiff = async (): Promise<void> => {
    if (!path) return
    const bufferHas =
      buffer !== null && !bufferEqual && ((buffer.added ?? 0) > 0 || (buffer.removed ?? 0) > 0)
    const diskHas =
      status?.changed === true && ((status.added ?? 0) > 0 || (status.removed ?? 0) > 0)
    // Unsaved editor work outranks the disk file: on large documents the
    // bridge answers dirty-only (no counts), so `bufferHas` can never fire
    // there, and a moved HEAD plus a stale disk would silently replace the
    // user's edits with the last-saved file ("inserted a chunk - it did not
    // show up in the changes at all" - user report, after a commit).
    const mode = bufferHas
      ? 'buffer'
      : buffer?.dirty === true && !bufferEqual
        ? 'buffer'
        : diskHas
          ? 'disk'
          : diskChanged
            ? 'disk'
            : buffer !== null && !bufferEqual
              ? 'buffer'
              : 'disk'
    setChangesDiffOpen(true)
    setChangesDiffLoading(true)
    setChangesDiff(null)
    try {
      const d = await api.diffHead(path, mode)
      if (pathRef.current === path) setChangesDiff(d)
    } catch {
      if (pathRef.current === path) setChangesDiff(null)
    } finally {
      setChangesDiffLoading(false)
    }
  }

  /** the hunk body shared by both diff modals */

  // The live buffer's extracted text is the source of truth (old docs pane):
  // when it equals HEAD (user undid edits back to the clean point) the dirty
  // flag alone must not keep claiming changes. Disk-vs-HEAD still counts when
  // the buffer is clean.
  const bufferEqual = buffer?.equal === true
  const diskChanged = status?.changed === true
  const showChanges = bufferEqual ? diskChanged : buffer?.dirty === true || diskChanged
  const editorDirtyLabel = buffer?.dirty === true && !bufferEqual
  const hasChanges =
    (buffer?.dirty === true && !bufferEqual) ||
    status?.changed === true ||
    // nothing committed yet but a file exists: the first commit is the one
    // that starts the history, so it must never be blocked
    (path !== null && status?.ok === true && !status?.headOid)

  const doCommit = async (): Promise<void> => {
    if (!path || committing) return
    setCommitting(true)
    try {
      const res = await api.commit(path, commitMessage.trim())
      if (pathRef.current === path) {
        if (res.ok) {
          setCommitMessage('')
          setNotice(null)
          void refreshList(path)
          refreshLive(path)
        } else {
          setNotice(res.error ?? 'commit failed')
        }
      }
    } catch (err) {
      if (pathRef.current === path) setNotice(String(err))
    } finally {
      setCommitting(false)
    }
  }

  const doRestore = async (v: DocVersion): Promise<void> => {
    if (!path || restoring) return
    setConfirmId(null)
    setRestoring(true)
    try {
      const res = await api.restore(path, v.oid)
      if (pathRef.current === path) {
        if (res.ok) {
          setNotice(null)
          void refreshList(path)
          refreshLive(path)
        } else {
          setNotice(res.error ?? 'restore failed')
        }
      }
    } catch (err) {
      if (pathRef.current === path) setNotice(String(err))
    } finally {
      setRestoring(false)
    }
  }

  /** Delete one version (design 2026-12-25): a real deletion — the store
   *  rebuilds the chain without it. The disk document is untouched, so no tab
   *  reload is needed. A diff selection built on the deleted oid is dropped
   *  together with its modal (the store no longer has that version). */
  const doDelete = async (v: DocVersion): Promise<void> => {
    if (!path || deleting) return
    setDeleteId(null)
    setDeleting(true)
    try {
      const res = await api.remove(path, v.oid)
      if (pathRef.current === path) {
        if (res.ok) {
          setNotice(null)
          if (first?.oid === v.oid || second?.oid === v.oid) {
            setFirst(null)
            setSecond(null)
            if (diffOpen) setDiffOpen(false)
          }
          void refreshList(path)
          refreshLive(path)
        } else {
          setNotice(
            res.reason === 'base-protected'
              ? t('versionsDeleteBaseProtected')
              : t('versionsDeleteFailed'),
          )
        }
      }
    } catch {
      if (pathRef.current === path) setNotice(t('versionsDeleteFailed'))
    } finally {
      setDeleting(false)
    }
  }

  /** Export the full history to a zip (design 2026-12-25): the main process
   *  owns the native save dialog (remembered folder); a cancel is silent, the
   *  no-history race shows its own line. */
  const doExport = async (): Promise<void> => {
    if (!path || exporting) return
    setExporting(true)
    try {
      const res = await api.exportTo(path)
      if (pathRef.current === path) {
        if (res.ok) {
          setNotice(t('versionsExportDone'))
        } else if (res.canceled) {
          setNotice(null)
        } else if (res.error === 'no-history') {
          setNotice(t('versionsExportNoHistory'))
        } else {
          setNotice(t('versionsExportFailed'))
        }
      }
    } catch {
      if (pathRef.current === path) setNotice(t('versionsExportFailed'))
    } finally {
      setExporting(false)
    }
  }

  /** Inline diff preview (design 2026-12-25, round 3): the version against
   *  the one before it in the chain — "what changed in this save". Lazy via
   *  the existing diff IPC, cached per oid pair, one expanded at a time; the
   *  base has no previous version and no eye icon. */
  const togglePreview = async (v: DocVersion): Promise<void> => {
    if (!path) return
    const index = versions.findIndex((x) => x.oid === v.oid)
    const prev = index >= 0 ? versions[index + 1] : undefined
    if (!prev) return
    if (previewOid === v.oid) {
      setPreviewOid(null)
      return
    }
    const req = ++previewReqRef.current
    setPreviewOid(v.oid)
    const key = `${prev.oid}->${v.oid}`
    // the same states as the full diff viewer: equal text with differing bytes
    // (formatting, media, metadata) is "content changed", not "no changes"
    const stateOf = (d: TextDiff | null): 'error' | 'empty' | 'content' | 'ready' =>
      d === null ? 'error' : !d.equal ? 'ready' : d.contentChanged === true ? 'content' : 'empty'
    const cached = previewCacheRef.current.get(key)
    if (cached !== undefined) {
      setPreviewDiff(cached)
      setPreviewState(stateOf(cached))
      return
    }
    setPreviewDiff(null)
    setPreviewState('loading')
    try {
      const d = await api.diff(path, prev.oid, v.oid)
      previewCacheRef.current.set(key, d)
      if (pathRef.current === path && req === previewReqRef.current) {
        setPreviewDiff(d)
        setPreviewState(stateOf(d))
      }
    } catch {
      if (pathRef.current === path && req === previewReqRef.current) {
        setPreviewDiff(null)
        setPreviewState('error')
      }
    }
  }

  /** Sync the mirror branches with the remote (round-5 design): push all +
   *  fetch + fast-forward locals. A diverged result warns instead of the
   *  generic done line; the stable error codes map to their own notices. */
  const doGitSync = async (): Promise<void> => {
    if (!path || gitBusy) return
    setGitBusy(true)
    try {
      const res = await api.gitSync(path)
      if (pathRef.current === path) {
        if (res.ok) {
          setNotice(res.diverged?.length ? t('versionsGitDiverged') : t('versionsGitSyncDone'))
        } else if (res.error === 'no-remote') {
          setNotice(t('versionsGitNoRemote'))
        } else if (res.error === 'no-https-remote') {
          setNotice(t('versionsGitNoHttps'))
        } else {
          setNotice(t('versionsGitSyncFailed'))
        }
      }
    } catch {
      if (pathRef.current === path) setNotice(t('versionsGitSyncFailed'))
    } finally {
      setGitBusy(false)
    }
  }

  const submitGitAuth = (): void => {
    if (!gitAuth) return
    api.gitAuthReply(gitAuth.reqId, { username: gitUser, password: gitToken })
    setGitAuth(null)
    setGitUser('')
    setGitToken('')
  }

  const cancelGitAuth = (): void => {
    if (!gitAuth) return
    api.gitAuthReply(gitAuth.reqId, null)
    setGitAuth(null)
    setGitUser('')
    setGitToken('')
  }

  const toggleMirror = (): void => {
    const next = !mirrorEnabled
    setMirrorEnabled(next)
    void api.mirrorSet(next).catch(() => undefined)
  }

  // single naming source shared with the diff viewer (2026-12-25 user
  // report): timeline, selectors, split labels and modal titles can no
  // longer drift apart — raw `manual`/`commit` never reaches the screen
  const sourceLabel = (source: string): string => versionSourceLabel(t, source)

  const formatSize = (bytes: number): string => {
    if (bytes < 1024) return `${bytes} B`
    if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`
    return `${(bytes / (1024 * 1024)).toFixed(1)} MB`
  }

  /** relative time ("2 hours ago") with the absolute time in the tooltip */
  const formatRelative = (iso: string): string => {
    const then = new Date(iso).getTime()
    const diffMs = Date.now() - then
    const abs = new Date(iso).toLocaleString(dateLocale)
    if (diffMs < 0) return abs
    const sec = Math.floor(diffMs / 1000)
    const withN = (key: Parameters<typeof t>[0], n: number): string =>
      t(key).replace('{n}', String(n))
    if (sec < 60) return t('versionsJustNow')
    const min = Math.floor(sec / 60)
    if (min < 60) return withN('versionsMinutesAgo', min)
    const hours = Math.floor(min / 60)
    if (hours < 24) return withN('versionsHoursAgo', hours)
    const days = Math.floor(hours / 24)
    if (days < 30) return withN('versionsDaysAgo', days)
    const months = Math.floor(days / 30)
    if (months < 12) return withN('versionsMonthsAgo', months)
    return withN('versionsYearsAgo', Math.floor(months / 12))
  }

  if (!state?.open) return null

  const bufferStatsUsable =
    buffer !== null && !bufferEqual && ((buffer.added ?? 0) > 0 || (buffer.removed ?? 0) > 0)
  const changesStats = bufferStatsUsable
    ? { added: buffer!.added ?? 0, removed: buffer!.removed ?? 0 }
    : diskChanged && ((status?.added ?? 0) > 0 || (status?.removed ?? 0) > 0)
      ? { added: status!.added ?? 0, removed: status!.removed ?? 0 }
      : null

  return (
    <aside className="sv-drawer" aria-label={t('versionsTitle')}>
      <div className="sv-head">
        <div className="sv-head-top">
          <span className="sv-title">{t('versionsTitle')}</span>
          <div className="sv-head-actions">
            <button
              type="button"
              className="sv-export-btn"
              title={t('versionsExport')}
              aria-label={t('versionsExport')}
              disabled={exporting || versions.length === 0}
              onClick={() => void doExport()}
            >
              {exporting ? (
                '…'
              ) : (
                /* download arrow: export the full version history to a zip */
                <svg width="14" height="14" viewBox="0 0 24 24" fill="none" aria-hidden="true">
                  <path
                    d="M12 4v10m0 0l-4-4m4 4l4-4M5 19h14"
                    stroke="currentColor"
                    strokeWidth="1.6"
                    strokeLinecap="round"
                    strokeLinejoin="round"
                  />
                </svg>
              )}
            </button>
            <label
              className="sv-mirror"
              data-tip={t('versionsMirrorTip')}
              title={t('versionsMirrorTip')}
            >
              <input
                type="checkbox"
                checked={mirrorEnabled}
                onChange={toggleMirror}
                aria-label={t('versionsMirrorToggle')}
              />
              <span className="sv-mirror-switch" aria-hidden="true" />
            </label>
            <button
              type="button"
              className="sv-close-btn"
              aria-label={t('versionsClose')}
              title={t('versionsClose')}
              onClick={() => api.close()}
            >
              ✕
            </button>
          </div>
        </div>
        {path && (
          <div className="sv-path" title={path}>
            {baseName(path)}
          </div>
        )}
        {gitInfo?.repoRoot && (
          <div className="sv-git-row">
            <button
              type="button"
              className="sv-git-btn"
              title={gitInfo.remotes.length === 0 ? t('versionsGitNoRemote') : t('versionsGitSync')}
              aria-label={t('versionsGitSync')}
              disabled={gitBusy || gitInfo.remotes.length === 0}
              onClick={() => void doGitSync()}
            >
              {gitBusy ? (
                '…'
              ) : (
                /* circular arrow: sync the mirror branches with the remote */
                <svg width="13" height="13" viewBox="0 0 24 24" fill="none" aria-hidden="true">
                  <path
                    d="M20 12a8 8 0 1 1-2.34-5.66M20 4v4h-4"
                    stroke="currentColor"
                    strokeWidth="1.8"
                    strokeLinecap="round"
                    strokeLinejoin="round"
                  />
                </svg>
              )}
            </button>
            <button
              type="button"
              className="sv-git-btn"
              title={t('versionsGitOpenRepo')}
              aria-label={t('versionsGitOpenRepo')}
              onClick={() => {
                if (path) void api.gitOpen(path)
              }}
            >
              {/* folder: open the external repository in the file manager */}
              <svg width="13" height="13" viewBox="0 0 24 24" fill="none" aria-hidden="true">
                <path
                  d="M3 6h6l2 2.5h10V19H3V6Z"
                  stroke="currentColor"
                  strokeWidth="1.8"
                  strokeLinejoin="round"
                />
              </svg>
            </button>
            <button
              type="button"
              className="sv-git-btn"
              title={t('versionsGitCopyPath')}
              aria-label={t('versionsGitCopyPath')}
              onClick={() => {
                if (!path) return
                void api.gitCopyPath(path).then((ok) => {
                  if (ok && pathRef.current === path) setNotice(t('versionsGitCopied'))
                })
              }}
            >
              {/* copy: put the repository path on the clipboard */}
              <svg width="13" height="13" viewBox="0 0 24 24" fill="none" aria-hidden="true">
                <path
                  d="M9 9h11v11H9V9Zm-4 6H4V4h11v1"
                  stroke="currentColor"
                  strokeWidth="1.8"
                  strokeLinejoin="round"
                />
              </svg>
            </button>
            <span className="sv-git-path" title={gitInfo.repoRoot}>
              {baseName(gitInfo.repoRoot)}
            </span>
          </div>
        )}
        {gitAuth && (
          <div className="sv-git-auth">
            <div className="sv-git-auth-tip">{t('versionsGitAuthTip')}</div>
            <div className="sv-git-auth-url" title={gitAuth.url}>
              {gitAuth.url}
            </div>
            <input
              className="sv-git-auth-input"
              value={gitUser}
              placeholder={t('versionsGitUser')}
              aria-label={t('versionsGitUser')}
              onChange={(e) => setGitUser(e.target.value)}
            />
            <input
              className="sv-git-auth-input"
              type="password"
              value={gitToken}
              placeholder={t('versionsGitToken')}
              aria-label={t('versionsGitToken')}
              onChange={(e) => setGitToken(e.target.value)}
              onKeyDown={(e) => {
                if (e.key === 'Enter') submitGitAuth()
              }}
            />
            <div className="sv-confirm-actions">
              <button type="button" className="sv-restore-btn" onClick={submitGitAuth}>
                {t('versionsGitAuthOk')}
              </button>
              <button type="button" onClick={cancelGitAuth}>
                {t('versionsCancel')}
              </button>
            </div>
          </div>
        )}
        {status?.headShortOid && (
          <div className="sv-head-info">
            <span className="sv-head-oid">{status.headShortOid}</span>
            {status.headMessage && (
              <span className="sv-head-msg" title={status.headMessage}>
                {status.headMessage}
              </span>
            )}
            {status.headTs && <span className="sv-head-time">{formatRelative(status.headTs)}</span>}
          </div>
        )}
        {notice && (
          <div className="sv-notice" title={notice}>
            {notice}
          </div>
        )}
      </div>

      {/* ── working tree changes ── */}
      <div className="sv-section">
        <div className="sv-section-label">{t('versionsChanges')}</div>
        {showChanges ? (
          <div className="sv-changes-indicator">
            <span className="sv-changes-dot" />
            <span className="sv-changes-text">
              {editorDirtyLabel ? t('versionsEditorDirty') : t('versionsDiskDirty')}
            </span>
            {changesStats ? (
              <span className="sv-changes-stats">
                {changesStats.added > 0 && (
                  <button
                    type="button"
                    className="sv-changes-stat-add"
                    title={t('versionsChangesDiffTip')}
                    onClick={() => void openChangesDiff()}
                  >
                    +{changesStats.added}
                  </button>
                )}
                {changesStats.removed > 0 && (
                  <button
                    type="button"
                    className="sv-changes-stat-del"
                    title={t('versionsChangesDiffTip')}
                    onClick={() => void openChangesDiff()}
                  >
                    −{changesStats.removed}
                  </button>
                )}
              </span>
            ) : (
              // bytes changed but the extracted text did not: still open the
              // diff, the docs pane never left the user without a way in
              <button
                type="button"
                className="sv-changes-stat-diff"
                title={t('versionsChangesDiffTip')}
                onClick={() => void openChangesDiff()}
              >
                {t('versionsDiffButton')}
              </button>
            )}
          </div>
        ) : (
          <div className="sv-changes-clean">
            <span className="sv-changes-check">✓</span>
            <span>{t('versionsNoChanges')}</span>
          </div>
        )}
      </div>

      {/* ── commit ── */}
      <div className="sv-section">
        <div className="sv-section-label">{t('versionsCommitSection')}</div>
        <div className="sv-commit-row">
          <input
            className="sv-commit-input"
            type="text"
            placeholder={t('versionsCommitPlaceholder')}
            value={commitMessage}
            onChange={(e) => setCommitMessage(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter' && !committing) void doCommit()
            }}
            disabled={committing}
          />
          <button
            type="button"
            className="sv-commit-btn"
            onClick={() => void doCommit()}
            disabled={committing || restoring || !hasChanges}
            title={hasChanges ? t('versionsCommitSection') : t('versionsCommitNothing')}
          >
            {committing ? '…' : t('versionsCommit')}
          </button>
        </div>
      </div>

      {/* ── history ── */}
      <div className="sv-section sv-history">
        <div className="sv-section-label">
          {t('versionsHistoryLabel')}
          {versions.length > 0 && <span className="sv-count">{versions.length}</span>}
        </div>
        <div className="sv-list">
          {loading && <div className="sv-empty">{t('versionsLoading')}</div>}
          {!loading && !path && <div className="sv-empty">{t('versionsEmpty')}</div>}
          {!loading && path && versions.length === 0 && (
            <div className="sv-empty">{t('versionsEmpty')}</div>
          )}
          {!loading &&
            versions.map((v, index) => (
              <div
                key={v.oid}
                className={`sv-node${first?.oid === v.oid ? ' sv-node-selected' : ''}${
                  confirmId === v.oid ? ' sv-node-confirm' : ''
                }${deleteId === v.oid ? ' sv-node-confirm' : ''}`}
                onClick={() => clickVersion(v)}
              >
                <div className="sv-timeline">
                  <span
                    className="sv-dot"
                    style={{ background: SOURCE_COLOR[v.source] ?? 'var(--text-dim)' }}
                    title={sourceLabel(v.source)}
                  />
                  {index < versions.length - 1 && <span className="sv-line-connector" />}
                </div>
                <div className="sv-body">
                  <div className="sv-line">
                    <span
                      className="sv-source"
                      style={{ color: SOURCE_COLOR[v.source] ?? 'var(--text-dim)' }}
                    >
                      {sourceLabel(v.source)}
                    </span>
                    {v.message && v.message !== v.source && (
                      <span className="sv-message">{v.message}</span>
                    )}
                    <span
                      className="sv-time"
                      title={`${new Date(v.ts).toLocaleString(dateLocale)} · ${formatRelative(v.ts)}`}
                    >
                      {versionStamp(v, dateLocale)}
                    </span>
                    <span className="sv-time-rel">{formatRelative(v.ts)}</span>
                  </div>
                  <div className="sv-meta">
                    {v.sizeBytes > 0 && <span className="sv-size">{formatSize(v.sizeBytes)}</span>}
                    <span className="sv-oid" title={v.oid}>
                      {v.shortOid}
                    </span>
                    {v.externalGit && <span className="sv-external">⎇</span>}
                  </div>
                  {deleteId === v.oid ? (
                    <div className="sv-confirm sv-confirm-delete">
                      <span>
                        {t('versionsDeleteConfirm')} {t('versionsDeleteIrreversible')}
                        {mirrorEnabled ? ` ${t('versionsDeleteMirrorNote')}` : ''}
                      </span>
                      <div className="sv-confirm-actions">
                        <button
                          type="button"
                          className="sv-delete-confirm-btn"
                          disabled={deleting}
                          onClick={(e) => {
                            e.stopPropagation()
                            void doDelete(v)
                          }}
                        >
                          {deleting ? '…' : t('versionsDelete')}
                        </button>
                        <button
                          type="button"
                          onClick={(e) => {
                            e.stopPropagation()
                            setDeleteId(null)
                          }}
                        >
                          {t('versionsCancel')}
                        </button>
                      </div>
                    </div>
                  ) : confirmId === v.oid ? (
                    <div className="sv-confirm">
                      <span>
                        {t('versionsRestoreConfirm')}
                        {buffer?.dirty ? ` ${t('versionsRestoreConfirmDirty')}` : ''}
                      </span>
                      <div className="sv-confirm-actions">
                        <button
                          type="button"
                          className="sv-restore-btn"
                          disabled={restoring}
                          onClick={(e) => {
                            e.stopPropagation()
                            void doRestore(v)
                          }}
                        >
                          {restoring ? '…' : t('versionsRestore')}
                        </button>
                        <button
                          type="button"
                          onClick={(e) => {
                            e.stopPropagation()
                            setConfirmId(null)
                          }}
                        >
                          {t('versionsCancel')}
                        </button>
                      </div>
                    </div>
                  ) : (
                    <div className="sv-version-actions">
                      <button
                        type="button"
                        className="sv-restore-btn"
                        disabled={restoring}
                        onClick={(e) => {
                          e.stopPropagation()
                          setConfirmId(v.oid)
                          setDeleteId(null)
                        }}
                      >
                        {t('versionsRestore')}
                      </button>
                      {first?.oid === v.oid ? (
                        <span className="sv-from-badge">{t('versionsSelectHint')}</span>
                      ) : (
                        <button
                          type="button"
                          className="sv-diff-btn"
                          onClick={(e) => {
                            e.stopPropagation()
                            clickVersion(v)
                          }}
                        >
                          {t('versionsDiffButton')}
                        </button>
                      )}
                      {index < versions.length - 1 && (
                        <button
                          type="button"
                          className={`sv-preview-btn${previewOid === v.oid ? ' active' : ''}`}
                          title={t('versionsPreview')}
                          aria-label={t('versionsPreview')}
                          aria-expanded={previewOid === v.oid}
                          onClick={(e) => {
                            e.stopPropagation()
                            void togglePreview(v)
                          }}
                        >
                          {/* eye: preview this version against the previous
                              one — inline, no modal (2026-12-25 round 3) */}
                          <svg
                            width="13"
                            height="13"
                            viewBox="0 0 24 24"
                            fill="none"
                            aria-hidden="true"
                          >
                            <path
                              d="M2.5 12S6 5.5 12 5.5 21.5 12 21.5 12 18 18.5 12 18.5 2.5 12 2.5 12Z"
                              stroke="currentColor"
                              strokeWidth="1.6"
                              strokeLinejoin="round"
                            />
                            <circle cx="12" cy="12" r="3" stroke="currentColor" strokeWidth="1.6" />
                          </svg>
                        </button>
                      )}
                      {v.oid !== versions[versions.length - 1]?.oid && (
                        <button
                          type="button"
                          className="sv-delete-btn"
                          title={t('versionsDelete')}
                          aria-label={t('versionsDelete')}
                          disabled={deleting}
                          onClick={(e) => {
                            e.stopPropagation()
                            setDeleteId(v.oid)
                            setConfirmId(null)
                          }}
                        >
                          {/* trash: delete this version — the base (the last
                              list entry) is the protected floor and has none */}
                          <svg
                            width="13"
                            height="13"
                            viewBox="0 0 24 24"
                            fill="none"
                            aria-hidden="true"
                          >
                            <path
                              d="M4 7h16M9 7V4h6v3M6.5 7l.9 12.1h9.2L17.5 7M10 11v5m4-5v5"
                              stroke="currentColor"
                              strokeWidth="1.6"
                              strokeLinecap="round"
                              strokeLinejoin="round"
                            />
                          </svg>
                        </button>
                      )}
                    </div>
                  )}
                  {previewOid === v.oid && (
                    <div className="sv-preview">
                      {previewState === 'loading' && (
                        <div className="sv-preview-line">{t('versionsLoading')}</div>
                      )}
                      {previewState === 'error' && (
                        <div className="sv-preview-line">{t('versionsPreviewFailed')}</div>
                      )}
                      {previewState === 'empty' && (
                        <div className="sv-preview-line">{t('versionsPreviewNoChanges')}</div>
                      )}
                      {previewState === 'content' && (
                        <div className="sv-preview-line">{t('versionsDiffContentChanged')}</div>
                      )}
                      {previewState === 'ready' && previewDiff && (
                        <>
                          <div className="sv-preview-stats">
                            <span className="sv-preview-add">+{previewDiff.addedCount}</span>{' '}
                            <span className="sv-preview-del">−{previewDiff.removedCount}</span>
                            {previewDiff.truncated && (
                              <span className="sv-preview-trunc">
                                {' '}
                                {t('versionsPreviewTruncated')}
                              </span>
                            )}
                          </div>
                          {previewDiff.hunks
                            .flatMap((h) => h.lines)
                            .slice(0, 30)
                            .map((line, li) => (
                              <div
                                key={li}
                                className={`sv-preview-line sv-preview-line-${line.kind}`}
                              >
                                {line.kind === 'add' ? '+' : line.kind === 'del' ? '−' : ' '}
                                {line.text}
                              </div>
                            ))}
                          {previewDiff.hunks.flatMap((h) => h.lines).length > 30 && (
                            <div className="sv-preview-more">
                              +{previewDiff.hunks.flatMap((h) => h.lines).length - 30}
                            </div>
                          )}
                          <button
                            type="button"
                            className="sv-preview-open"
                            onClick={(e) => {
                              e.stopPropagation()
                              const idx = versions.findIndex((x) => x.oid === v.oid)
                              const prev = idx >= 0 ? versions[idx + 1] : undefined
                              if (prev) void openDiff(prev, v)
                            }}
                          >
                            {t('versionsPreviewFullDiff')}
                          </button>
                        </>
                      )}
                    </div>
                  )}
                </div>
              </div>
            ))}
          {first && (
            <div className="sv-hint">
              {t('versionsSelectHint')}
              <button type="button" onClick={() => setFirst(null)}>
                ✕
              </button>
            </div>
          )}
        </div>
      </div>

      {diffOpen && (
        <div className="sv-overlay" onClick={closeDiff}>
          <div className="sv-modal sv-modal-diff" onClick={(e) => e.stopPropagation()}>
            <div className="sv-modal-head">
              <span>
                {`${first ? versionTitleName(t, first) : '?'} → ${
                  second ? versionTitleName(t, second) : '?'
                } · ${t('versionsDiffTitle')}`}
              </span>
              <button type="button" className="sv-close-btn" onClick={closeDiff}>
                ✕
              </button>
            </div>
            <VersionsDiffViewer
              diff={diff}
              loading={diffLoading}
              t={t}
              versions={versions}
              fromOid={first?.oid}
              toOid={second?.oid}
              onCheckpointChange={changeCheckpoint}
              onSwapCheckpoints={swapCheckpoints}
              dateLocale={dateLocale}
            />
          </div>
        </div>
      )}

      {changesDiffOpen && (
        <div className="sv-overlay" onClick={() => setChangesDiffOpen(false)}>
          <div className="sv-modal sv-modal-diff" onClick={(e) => e.stopPropagation()}>
            <div className="sv-modal-head">
              <span>{t('versionsChangesDiffTitle')}</span>
              <button
                type="button"
                className="sv-close-btn"
                onClick={() => setChangesDiffOpen(false)}
              >
                ✕
              </button>
            </div>
            <VersionsDiffViewer
              diff={changesDiff}
              loading={changesDiffLoading}
              t={t}
              dateLocale={dateLocale}
            />
          </div>
        </div>
      )}
    </aside>
  )
}
