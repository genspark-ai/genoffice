/**
 * Version-history IPC for the shell chrome (phase 1 of the shell versions
 * panel, 2026-12-24): a single read-only view of the git-backed store for
 * the ACTIVE TAB's document, whatever editor app owns it. The docs app keeps
 * its own full-featured pane (restore, commit, mirror); this surface is the
 * entry point every non-docs app was missing — list + diff, no writes.
 *
 * Authorization: the shell renderer is trusted chrome, but a path is only
 * answerable for when it belongs to an OPEN TAB (the tab model is the
 * allow-list) — a compromised renderer cannot enumerate arbitrary stores.
 */
import type { DocVersion } from '@genoffice/doc-versioning'
import type { TextDiff } from '@genoffice/doc-diff'

/** width of the right versions drawer (px); the editor view shrinks by it */
export const VERSIONS_DRAWER_WIDTH = 340

export const VERSIONS_CHANNELS = {
  list: 'shell:versions:list',
  diff: 'shell:versions:diff',
  toggle: 'shell:versions:toggle',
  /** app ribbon entry: open the drawer for this document path (any sender
   *  whose path is an open tab; the path allow-list is the authorization) */
  toggleFor: 'shell:versions:toggle-for',
  /** app ribbon entry without path plumbing: open/refresh the drawer for the
   *  ACTIVE tab's document; authorized when the sender is that tab's own
   *  editor view (or the shell chrome) */
  toggleActive: 'shell:versions:toggle-active',
  close: 'shell:versions:close',
  state: 'shell:versions:state',
  stateChanged: 'shell:versions:state-changed',
  /** working-tree status of one document (disk vs HEAD + line stats) */
  status: 'shell:versions:status',
  /** commit the current state of a document with a message */
  commit: 'shell:versions:commit',
  /** write a version's bytes to disk and reload the owning tab */
  restore: 'shell:versions:restore',
  /** delete one version from the document's history (real deletion: the
   *  chain is rebuilt without it; base is protected; the external mirror
   *  keeps its own history — 2026-12-25 design) */
  delete: 'shell:versions:delete',
  /** export the document's full version history to a zip archive
   *  (native save dialog unless an explicit path is passed — for tests) */
  export: 'shell:versions:export',
  /** external-git sync of the document's mirror repository
   *  (design 2026-12-25, round 5): info / sync / open / copy-path */
  gitInfo: 'shell:versions:git-info',
  gitSync: 'shell:versions:git-sync',
  gitOpen: 'shell:versions:git-open',
  gitCopyPath: 'shell:versions:git-copy-path',
  /** main → chrome: the sync transport got a 401 — show the inline auth row */
  gitAuthRequest: 'shell:versions:git-auth-request',
  /** chrome → main: the credentials answer (null = canceled) */
  gitAuthReply: 'shell:versions:git-auth-reply',
  /** external-git mirror toggle (per userData, like the docs pane's) */
  mirrorGet: 'shell:versions:mirror-get',
  mirrorSet: 'shell:versions:mirror-set',
  /** main → chrome: a commit landed for a document; repaint on path match */
  changed: 'shell:versions:changed',
  /** main → owning editor view: hand over the live buffer (dirty + text;
   *  bytes on purpose=full). Payload after reqId is the purpose. */
  bufferRequest: 'shell:versions:buffer-request',
  /** editor view → main: the live buffer answer to a request */
  bufferReply: 'shell:versions:buffer-reply',
  /** chrome → main: dirty flag + line stats of the live buffer vs HEAD */
  bufferStats: 'shell:versions:buffer-stats',
  /** main → docs view: restore a version into the editor (disk untouched
   *  until the next save — the docx restore semantics the docs pane had) */
  restoreDocx: 'shell:versions:restore-docx',
  /** docs view → main: outcome of a restore-docx request (reqId, ok, error?) */
  restoreDocxReply: 'shell:versions:restore-docx-reply',
  /** chrome → main: a diff modal is open — temporarily hide the active
   *  editor WebContentsView, which is painted ABOVE all shell DOM (otherwise
   *  the modal renders behind the document and only the dimmed drawer is
   *  visible) */
  modal: 'shell:versions:modal',
  /** chrome → main: diff of HEAD against the live buffer or the disk file —
   *  the +N/−N line of the CHANGES section opens it (docs pane parity) */
  diffHead: 'shell:versions:diff-head',
  /** main → docs view: run the proven docx commit on the live buffer */
  commitDocx: 'shell:versions:commit-docx',
  /** docs view → main: the outcome of a commit-docx request */
  commitDocxReply: 'shell:versions:commit-docx-reply',
} as const

export interface VersionsDrawerState {
  open: boolean
  /** the document the drawer versions: the active tab's file, or an
   *  explicit path from the tab menu / an app ribbon; null when neither */
  path: string | null
  /** bumped on every open/refresh request so the chrome repaints the list
   *  even when open+path are unchanged (ribbon entry on an open drawer) */
  rev: number
}

/** working-tree status of one document, like the docs pane's status poll */
export interface VersionsStatus {
  ok: boolean
  /** disk differs from HEAD (saved but uncommitted changes) */
  changed?: boolean
  headOid?: string
  headShortOid?: string
  headMessage?: string
  headTs?: string
  /** line stats of the disk-vs-HEAD difference, when extractable */
  added?: number
  removed?: number
  error?: string
}

/**
 * Why the shell asks for the live buffer: `stats` is the once-a-second CHANGES
 * poll and must stay cheap (no document serialization), `full` is a commit or
 * HEAD-vs-buffer diff and needs the real bytes.
 */
export type VersionsBufferPurpose = 'stats' | 'diff' | 'commit'

/** the live editor buffer of a document, from the owning app's renderer/main */
export interface VersionsBufferInfo {
  bytes: Uint8Array | null
  /** the current text, when the app can hand it over cheaply (no
   *  serialization): the +N/−N line of the CHANGES section comes from it */
  text?: string | null
  /** the editor holds unsaved changes */
  dirty: boolean
  /** the app failed to flush/serialize the live buffer (commit must not fall
   *  back to stale disk bytes and silently drop the user's edits) */
  error?: string
  /** buffer-vs-HEAD stats computed inside the owning app (docs computes them
   *  with the same extractor as HEAD: ProseMirror text would misreport
   *  headings/tables/footnotes) */
  stats?: { added?: number; removed?: number; equal?: boolean }
}

/** live-buffer state for the panel's CHANGES section */
export interface VersionsBufferStats {
  dirty: boolean
  /** line stats of buffer-vs-HEAD, when the text is extractable */
  added?: number
  removed?: number
  /** true when the live buffer's extracted text equals HEAD (undo back to
   *  the clean point hides the dirty indicator even if the dirty flag lags) */
  equal?: boolean
}

export interface VersionsCommitResult {
  ok: boolean
  error?: string
}

export interface VersionsDeleteResult {
  ok: boolean
  /** machine-readable refusal: the oid is not in this document's history,
   *  the target is the protected base version, or the document has no branch */
  reason?: string
  newHeadOid?: string
  error?: string
}

export interface VersionsExportResult {
  ok: boolean
  /** number of versions written into the archive */
  versions?: number
  /** the user cancelled the save dialog — not an error */
  canceled?: boolean
  error?: string
}

/** external-git state of one document (the mirror repository, if any) */
export interface VersionsGitInfo {
  /** the external repository root, null when the document lives outside one */
  repoRoot: string | null
  remotes: string[]
  mirrorBranches: string[]
}

export interface VersionsGitSyncResult {
  ok: boolean
  pushed?: string[]
  /** local mirror branches fast-forwarded to the fetched remote state */
  pulled?: string[]
  /** branches skipped: local and remote diverged (never merged/rewritten) */
  diverged?: string[]
  /** stable codes the panel maps to i18n: 'no-remote' | 'no-https-remote';
   *  anything else is a transport string shown via the generic failure */
  error?: string
}

/** git credentials entered in the panel's inline auth row */
export interface GitCredentials {
  username: string
  password: string
}

export interface ShellVersionsApi {
  /** versions of a document path, newest first; [] when unknown/unversioned */
  list(path: string): Promise<DocVersion[]>
  /** unified diff between two versions; null when either blob is unreadable */
  diff(path: string, oidA: string, oidB: string): Promise<TextDiff | null>
  /** open/close the right drawer for the active tab's document */
  toggle(): void
  /** close the drawer */
  close(): void
  /** current drawer state (open + which document) */
  state(): Promise<VersionsDrawerState>
  /** main → chrome: the drawer state changed (toggle from anywhere, tab
   *  switch, menu action) — refetch state() and repaint */
  onStateChanged(handler: (state: VersionsDrawerState) => void): () => void
  /** working-tree status (disk vs HEAD) + line stats for one document */
  status(path: string): Promise<VersionsStatus>
  /** commit the current state (live buffer when the app hands it over, else
   *  disk) with a message; the commit broadcast repaints every open drawer */
  commit(path: string, message: string): Promise<VersionsCommitResult>
  /** write a version's bytes to disk and reload the owning tab on them */
  restore(path: string, oid: string): Promise<VersionsCommitResult>
  /** delete one version from the history (base is protected; the external
   *  mirror is not touched — design decision 2026-12-25) */
  remove(path: string, oid: string): Promise<VersionsDeleteResult>
  /** export the full version history to a zip (one file per version +
   *  manifest.json); an explicit zipPath skips the native save dialog (tests) */
  exportTo(path: string, zipPath?: string): Promise<VersionsExportResult>
  /** external-git state of the document (repo root, remotes, mirror branches) */
  gitInfo(path: string): Promise<VersionsGitInfo>
  /** push every genoffice/* mirror branch + fetch + fast-forward locals;
   *  credentials are asked through the inline auth row when the remote 401s */
  gitSync(path: string): Promise<VersionsGitSyncResult>
  /** open the document's external repository root in the file manager */
  gitOpen(path: string): Promise<boolean>
  /** copy the external repository root path to the clipboard */
  gitCopyPath(path: string): Promise<boolean>
  /** main → chrome: the transport demands credentials for a remote */
  onGitAuthRequest(handler: (req: { reqId: string; url: string }) => void): () => void
  /** chrome → main: the credentials answer to an auth request (null cancels) */
  gitAuthReply(reqId: string, creds: GitCredentials | null): void
  /** external-git mirror setting */
  mirrorGet(): Promise<boolean>
  mirrorSet(enabled: boolean): Promise<void>
  /** main → chrome: a commit landed; repaint the list when the path matches
   *  the open document (no click, no tab switch — 2026-12-24 reactivity fix) */
  onChanged(handler: (info: { path: string; headOid: string }) => void): () => void
  /** dirty flag + line stats of the live editor buffer vs HEAD; null when the
   *  owning app does not answer the buffer bridge */
  bufferStats(path: string): Promise<VersionsBufferStats | null>
  /** diff of HEAD against the live buffer (bridge) or the disk file; null
   *  when either side is unreadable or the text is not extractable */
  diffHead(path: string, mode: 'buffer' | 'disk'): Promise<TextDiff | null>
  /** hide/show the active editor view while a diff modal covers the window */
  setModal(open: boolean): void
}

declare global {
  interface Window {
    genofficeVersions: ShellVersionsApi
  }
}
