/**
 * Git-backed document version history (isomorphic-git; no Electron, no
 * external git binary, no native dependencies).
 *
 * Storage model: one bare-ish repository per GenOffice `userData` root, with a
 * stable in-repo path per tracked document (see `repoNameFor`). Every tracked
 * document gets its own branch (`doc/<slug>`), so the history of one document
 * never mixes with another's and `log`/`readBlob` stay per-document without
 * path filters.
 *
 * Concurrency: commits are serialized per repository through a promise chain
 * (see `withRepoLock`). isomorphic-git's `commit` moves the branch ref without
 * locking, so two parallel commits would race and orphan one of them; the
 * chain guarantees each commit reads the ref its parent was written from.
 *
 * Failure policy: versioning is best-effort. Every public method returns
 * `null`/`[]` instead of throwing on repository damage, so a corrupted
 * history store can never break document save or open.
 */

import { createHash } from 'node:crypto'
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs'
import { mkdir, stat } from 'node:fs/promises'
import { basename, dirname, extname, join, relative } from 'node:path'
import * as git from 'isomorphic-git'
import type { FsClient } from 'isomorphic-git'
import http from 'isomorphic-git/http/node'
import fsp from 'node:fs/promises'
import JSZip from 'jszip'

/**
 * Commit notification (2026-12-24, unified versions panel): every real commit
 * (a new oid) reports itself here so the shell chrome can broadcast it to the
 * versions drawer — the panel then repaints the moment a save/autosave/AI
 * commit lands, with no click and no tab switch. Listeners run inside the
 * repo lock; a throwing listener must never fail the commit itself.
 *
 * The registry lives on globalThis: every app bundles its own copy of this
 * package (the shell main and each app main are separate bundles in one
 * process), and a per-module Set would never see commits made by another
 * bundle's copy.
 */
export interface VersionsCommittedInfo {
  docPath: string
  headOid: string
}
type CommittedListener = (info: VersionsCommittedInfo) => void
interface RegistryHost {
  __genofficeVersionCommittedListeners?: Set<CommittedListener>
}
function committedListeners(): Set<CommittedListener> {
  const host = globalThis as RegistryHost
  return (host.__genofficeVersionCommittedListeners ??= new Set())
}

/** Subscribe to commits; the returned function unsubscribes. */
export function onVersionsCommitted(listener: CommittedListener): () => void {
  committedListeners().add(listener)
  return () => {
    committedListeners().delete(listener)
  }
}

function notifyCommitted(info: VersionsCommittedInfo): void {
  for (const listener of [...committedListeners()]) {
    try {
      listener(info)
    } catch {
      /* a broken listener must not fail the commit */
    }
  }
}

/**
 * One-shot commit message queue (2026-12-24): a shell-initiated commit of an
 * app whose live buffer can only be persisted by its own save pipeline (the
 * save hook then calls versionCommit fire-and-forget). The shell queues the
 * user's message for the path right before asking the app to flush; the next
 * commitVersion for that path consumes it, so the named commit is not replaced
 * by the generic save message. Shared through globalThis for the same reason
 * as the commit listeners: the shell and each app bundle their own copy.
 */
interface PendingMessageEntry {
  message: string
  ts: number
}
interface PendingMessageHost {
  __genofficePendingVersionMessages?: Map<string, PendingMessageEntry>
}
function pendingMessages(): Map<string, PendingMessageEntry> {
  const host = globalThis as PendingMessageHost
  return (host.__genofficePendingVersionMessages ??= new Map())
}

/** Queue a message consumed by the next commit of `docPath` (30s expiry). */
export function queueVersionCommitMessage(docPath: string, message: string): void {
  const trimmed = message.trim()
  if (!trimmed) return
  pendingMessages().set(docPath, { message: trimmed, ts: Date.now() })
}

/** Drop a queued message (the shell's fallback commit path finished without needing it). */
export function clearQueuedVersionCommitMessage(docPath: string): void {
  pendingMessages().delete(docPath)
}

function takeQueuedVersionCommitMessage(docPath: string): string | undefined {
  const map = pendingMessages()
  const entry = map.get(docPath)
  if (!entry) return undefined
  map.delete(docPath)
  if (Date.now() - entry.ts > 30_000) return undefined
  return entry.message
}

/** Node promise-based filesystem client for isomorphic-git. */
export function nodeFsClient(): FsClient {
  // The shape matches isomorphic-git's PromiseFsClient: a flat `promises`
  // object whose methods isomorphic-git binds directly.
  return {
    promises: {
      readFile: (p: string, opts?: unknown) => fsp.readFile(p, opts as never),
      writeFile: (p: string, data: unknown, opts?: unknown) =>
        fsp.writeFile(p, data as never, opts as never),
      unlink: (p: string) => fsp.unlink(p),
      readdir: (p: string, opts?: unknown) => fsp.readdir(p, opts as never),
      mkdir: (p: string, opts?: unknown) => fsp.mkdir(p, opts as never),
      rmdir: (p: string, opts?: unknown) => fsp.rmdir(p, opts as never),
      stat: (p: string) => fsp.stat(p),
      lstat: (p: string) => fsp.lstat(p),
      readlink: (p: string) => fsp.readlink(p),
      symlink: (target: string, p: string) => fsp.symlink(target, p),
      chmod: (p: string, mode: number) => fsp.chmod(p, mode),
    },
  }
}

// ────────────────────────────────────────────────────────────
// Types
// ────────────────────────────────────────────────────────────

/** One tracked document version. */
export interface DocVersion {
  /** Full commit oid (SHA-1 hex). */
  oid: string
  /** Short oid (7 hex chars), for display. */
  shortOid: string
  /** Commit message, e.g. `manual save` or `autosave`. */
  message: string
  /** UTC ISO timestamp of the commit. */
  ts: string
  /** Byte size of the document at this version. */
  sizeBytes: number
  /** Where the save came from: 'manual' | 'autosave' | 'ai' | 'convert' | 'restore' | 'base'. */
  source: VersionSource
  /** When set, this version was also mirrored into an external git repository. */
  externalGit?: {
    /** repository root path */
    repoRoot: string
    /** branch the mirror commits to */
    branch: string
  }
}

export type VersionSource =
  | 'manual'
  | 'autosave'
  | 'ai'
  | 'convert'
  | 'restore'
  | 'base'
  /** explicit "Commit" button in the versions panel (named snapshot of the
   *  live buffer), distinct from a save-triggered version */
  | 'commit'

/** Result of committing one document version. */
export interface CommitResult {
  ok: boolean
  /** Commit oid when a new commit was created. */
  oid?: string
  /** True when the content was byte-identical to HEAD and no commit was made. */
  skipped?: boolean
  error?: string
}

/** Options for {@link ensureRepo}. */
export interface EnsureRepoOptions {
  /** Absolute path of the GenOffice userData root; the repo lives at `<root>/doc-versions.git`. */
  userDataDir: string
  /** Absolute path of the document on disk (used to derive the in-repo name). */
  docPath: string
}

/** Options for {@link commitVersion}. */
export interface CommitVersionOptions extends EnsureRepoOptions {
  /** Exact bytes to store — the bytes that were (or are about to be) written to disk. */
  bytes: Uint8Array
  source: VersionSource
  /** Optional human-readable commit message (shown in the versions pane). */
  message?: string
  /** Commit author name; defaults to 'GenOffice'. */
  authorName?: string
  authorEmail?: string
}

// ────────────────────────────────────────────────────────────
// Repository naming
// ────────────────────────────────────────────────────────────

/**
 * In-repo path for a document: `<slug>-<hash8>.<ext>`. The slug keeps the
 * history readable in a git client; the hash keeps two documents with the same
 * name (different folders) distinct.
 */
export function repoNameFor(docPath: string): string {
  const normalized = docPath.replace(/\\/g, '/')
  const base = normalized.slice(normalized.lastIndexOf('/') + 1)
  const dot = base.lastIndexOf('.')
  const stem = dot > 0 ? base.slice(0, dot) : base
  const ext = dot > 0 ? base.slice(dot + 1) : 'bin'
  const slug =
    stem
      .toLowerCase()
      .replace(/[^a-z0-9\u0400-\u04ff]+/g, '-')
      .replace(/^-+|-+$/g, '')
      .slice(0, 40) || 'doc'
  const hash = createHash('sha1').update(docPath).digest('hex').slice(0, 8)
  return `${slug}-${hash}.${ext}`
}

/** Branch name for a document's history. */
export function branchFor(docPath: string): string {
  return `doc/${createHash('sha1').update(docPath).digest('hex').slice(0, 16)}`
}

/**
 * Move a document's version history from an old path to a new one (file
 * renamed or moved on disk). The branch is ref-renamed to the new path's
 * hash and the stored blob is rewritten under the new repo name, so the
 * history follows the file instead of being orphaned. Best-effort: returns
 * `{ ok: false }` when the old branch does not exist or the rename fails.
 */
export async function renameVersionBranch(options: {
  userDataDir: string
  oldPath: string
  newPath: string
}): Promise<{ ok: boolean; error?: string }> {
  const fs = nodeFsClient()
  const gitdir = repoDirFor(options.userDataDir)
  const oldBranch = branchFor(options.oldPath)
  const newBranch = branchFor(options.newPath)
  const oldName = repoNameFor(options.oldPath)
  const newName = repoNameFor(options.newPath)

  return withRepoLock(gitdir, async () => {
    try {
      // Resolve the old branch head; if it does not exist there is nothing to move.
      let head: string | null = null
      try {
        head = await git.resolveRef({ fs, gitdir, ref: oldBranch })
      } catch {
        return { ok: false, error: 'old branch does not exist' }
      }
      if (!head) return { ok: false, error: 'old branch head is null' }

      // Rebuild the tree under the new repo name so future commits and
      // readVersion/listVersions (which key on the new path) find the blob.
      const headTree = await git.readTree({ fs, gitdir, oid: head })
      const oldBlobEntry = headTree.tree.find((e) => e.path === oldName)
      if (!oldBlobEntry) return { ok: false, error: 'old blob not found in head tree' }

      const newTree = await git.writeTree({
        fs,
        gitdir,
        tree: [{ path: newName, mode: oldBlobEntry.mode, oid: oldBlobEntry.oid, type: 'blob' }],
      })
      const author = {
        name: 'GenOffice',
        email: 'genoffice@localhost',
        timestamp: Math.floor(Date.now() / 1000),
        timezoneOffset: 0,
      }
      const oid = await git.commit({
        fs,
        gitdir,
        message: `rename: ${options.oldPath} -> ${options.newPath}`,
        author,
        committer: author,
        tree: newTree,
        parent: [head],
        ref: `refs/heads/${newBranch}`,
      })

      // Delete the old branch so the old path no longer resolves history.
      // isomorphic-git's deleteRef needs the full ref path.
      try {
        await git.deleteRef({ fs, gitdir, ref: `refs/heads/${oldBranch}` })
      } catch {
        // best-effort cleanup
      }

      // BH-U: keep the version map consistent right away — drop the stale
      // old-path entry and record the new path. Without this the map keeps a
      // dead-branch entry until the next gc's pruneVersionMap (INV-4 only
      // held after gc, not after a rename).
      try {
        const map = readVersionMap(options.userDataDir)
        delete map[options.oldPath]
        map[options.newPath] = newBranch
        writeVersionMap(options.userDataDir, map)
      } catch {
        // best-effort: a missing map update only costs rename auto-migration
      }

      return { ok: true, oid }
    } catch (err) {
      return { ok: false, error: err instanceof Error ? err.message : String(err) }
    }
  })
}

/** Repository directory for a userData root. */
export function repoDirFor(userDataDir: string): string {
  return join(userDataDir, 'doc-versions.git')
}

// ────────────────────────────────────────────────────────────
// Path → branch map (survives external renames)
// ────────────────────────────────────────────────────────────

/**
 * A small JSON map stored in the repo dir: `{ [docPath]: branch }`. Written on
 * every commit and consulted on open to detect that a document was renamed
 * outside the app (old path gone from disk, new path has no branch yet but an
 * orphaned branch with the same content exists).
 */
interface VersionMap {
  [docPath: string]: string
}

function versionMapPath(userDataDir: string): string {
  return join(repoDirFor(userDataDir), 'version-map.json')
}

function readVersionMap(userDataDir: string): VersionMap {
  try {
    const raw = readFileSync(versionMapPath(userDataDir), 'utf8')
    const parsed = JSON.parse(raw)
    return typeof parsed === 'object' && parsed !== null ? (parsed as VersionMap) : {}
  } catch {
    return {}
  }
}

function writeVersionMap(userDataDir: string, map: VersionMap): void {
  try {
    mkdirSync(repoDirFor(userDataDir), { recursive: true })
    writeFileSync(versionMapPath(userDataDir), JSON.stringify(map, null, 2), 'utf8')
  } catch {
    // best-effort: a missing map only means we cannot auto-migrate
  }
}

/**
 * Detect an external rename: the current path has no branch in the map, but
 * some other path (whose file no longer exists on disk) does. When the user
 * renames a file outside the app and opens it under the new name, the old
 * entry is stale — migrate its history to the new path.
 *
 * Heuristic: exactly one orphaned entry with the same extension AND the same
 * basename (renames usually keep the name; moves do not) is a safe automatic
 * migration. Anything ambiguous (multiple orphans) is skipped to avoid mixing
 * unrelated histories.
 */
async function findExternalRenameCandidate(
  userDataDir: string,
  currentPath: string,
): Promise<string | null> {
  const map = readVersionMap(userDataDir)
  const currentBranch = branchFor(currentPath)
  // current path already has a branch → no migration needed
  if (map[currentPath] === currentBranch) return null

  const currentBase = basename(currentPath)
  const candidates: string[] = []
  for (const [oldPath, branch] of Object.entries(map)) {
    if (oldPath === currentPath) continue
    // old file must be gone from disk
    if (existsSync(oldPath)) continue
    // same extension AND same basename — an extension-only match could pull
    // the history of report.docx onto an unrelated budget.docx
    if (basename(oldPath) !== currentBase) continue
    const oldExt = oldPath.split('.').pop()?.toLowerCase() ?? ''
    const ext = currentPath.split('.').pop()?.toLowerCase() ?? ''
    if (oldExt !== ext) continue
    // verify the old branch actually exists in the repo — awaited: a
    // synchronous call here would leak an unhandled rejection into main
    try {
      const fs = nodeFsClient()
      const gitdir = repoDirFor(userDataDir)
      await git.resolveRef({ fs, gitdir, ref: branch })
      candidates.push(oldPath)
    } catch {
      continue
    }
  }
  // unambiguous: exactly one orphan
  return candidates.length === 1 ? candidates[0]! : null
}

// ────────────────────────────────────────────────────────────
// Per-repository lock
// ────────────────────────────────────────────────────────────

const repoLocks = new Map<string, Promise<unknown>>()

/**
 * Serialize `fn` per repository directory. isomorphic-git moves branch refs
 * without locking; without this, two saves landing at once would both read the
 * same parent and orphan one commit.
 */
async function withRepoLock<T>(repoDir: string, fn: () => Promise<T>): Promise<T> {
  const prev = repoLocks.get(repoDir) ?? Promise.resolve()
  const run = prev.then(fn, fn)
  // Keep the chain alive even on failure; drop the entry when we are the tail.
  const next = run.catch(() => undefined)
  repoLocks.set(repoDir, next)
  try {
    return await run
  } finally {
    if (repoLocks.get(repoDir) === next) repoLocks.delete(repoDir)
  }
}

// ────────────────────────────────────────────────────────────
// Core operations
// ────────────────────────────────────────────────────────────

/** True when `userDataDir/doc-versions.git` looks like an initialized repository. */
export async function repoExists(options: EnsureRepoOptions): Promise<boolean> {
  const gitdir = repoDirFor(options.userDataDir)
  try {
    const headStat = await stat(join(gitdir, 'HEAD'))
    return headStat.isFile()
  } catch {
    return false
  }
}

/**
 * Initialize the shared repository when missing. Idempotent and safe to call
 * on every document open.
 */
export async function ensureRepo(options: EnsureRepoOptions): Promise<boolean> {
  const fs = nodeFsClient()
  const gitdir = repoDirFor(options.userDataDir)
  try {
    await mkdir(options.userDataDir, { recursive: true })
    await git.init({ fs, gitdir, bare: true, defaultBranch: 'main' })
    // Detect an external rename: the current path has no branch, but an old
    // path (gone from disk) with the same filename has one → migrate history.
    const orphan = await findExternalRenameCandidate(options.userDataDir, options.docPath)
    if (orphan) {
      const migrated = await renameVersionBranch({
        userDataDir: options.userDataDir,
        oldPath: orphan,
        newPath: options.docPath,
      })
      if (migrated.ok) {
        // Drop the stale entry: leaving it would re-trigger the rename
        // detection (and its resolveRef rejection) on every subsequent open.
        const map = readVersionMap(options.userDataDir)
        delete map[orphan]
        writeVersionMap(options.userDataDir, map)
      }
    }
    // record the current path in the map so future opens can detect further renames
    const map = readVersionMap(options.userDataDir)
    const branch = branchFor(options.docPath)
    if (map[options.docPath] !== branch) {
      map[options.docPath] = branch
      writeVersionMap(options.userDataDir, map)
    }
    return true
  } catch (err) {
    // Already initialized (or unwritable): both are non-fatal for versioning.
    void err
    return false
  }
}

/**
 * Commit `bytes` as a new version of the document on its own branch.
 *
 * Skips (returns `skipped: true`) when the content hash already matches the
 * branch head, so autosave ticks that change nothing do not pile up commits.
 * Never throws: repository damage degrades to `{ ok: false, error }`.
 */
export async function commitVersion(options: CommitVersionOptions): Promise<CommitResult> {
  const fs = nodeFsClient()
  const gitdir = repoDirFor(options.userDataDir)
  const branch = branchFor(options.docPath)
  const name = repoNameFor(options.docPath)
  const authorName = options.authorName ?? 'GenOffice'
  const authorEmail = options.authorEmail ?? 'genoffice@localhost'

  return withRepoLock(gitdir, async () => {
    try {
      // Ensure the branch exists; on a fresh repo the first commit creates it.
      let head: string | null = null
      try {
        head = await git.resolveRef({ fs, gitdir, ref: branch })
      } catch {
        head = null
      }

      if (head) {
        // Dedup against the branch head: identical bytes → no commit. For
        // ZIP-based office containers, equal uncompressed content (entry
        // name + CRC + size) is also a no-op even when re-serialization
        // changed archive timestamps. Text equality is deliberately NOT used:
        // it silently dropped real edits whose text stayed the same
        // (formatting, images, PDF annotations, metadata).
        try {
          const headBlob = Buffer.from(
            (await git.readBlob({ fs, gitdir, oid: head, filepath: name })).blob,
          )
          if (sameDocumentContent(headBlob, Buffer.from(options.bytes))) {
            return { ok: true, skipped: true }
          }
        } catch {
          // Head has no such path yet (first commit on this branch): proceed.
        }
      }

      // The queued message from a shell-initiated flush-save is consumed here;
      // an explicit message wins and discards any stale queue entry so it can
      // never relabel a later unrelated commit. A commit carrying the queued
      // message was requested through the panel's Commit button even when the
      // app persisted it via its own save hook — label it `commit`, not the
      // save hook's `manual`.
      const queuedMessage = takeQueuedVersionCommitMessage(options.docPath)
      const explicitMessage = options.message?.trim()
      const effectiveMessage = explicitMessage || queuedMessage
      const source: VersionSource = queuedMessage && !explicitMessage ? 'commit' : options.source
      const writtenBlob = await git.writeBlob({ fs, gitdir, blob: options.bytes })
      const tree = await git.writeTree({
        fs,
        gitdir,
        tree: [{ path: name, mode: '100644', oid: writtenBlob, type: 'blob' }],
      })
      const timestamp = Math.floor(Date.now() / 1000)
      const author = { name: authorName, email: authorEmail, timestamp, timezoneOffset: 0 }
      const oid = await git.commit({
        fs,
        gitdir,
        message: appendSourceTrailer(effectiveMessage, source),
        author,
        committer: author,
        tree,
        parent: head ? [head] : undefined,
        // Each document commits onto its own branch; `ref` both creates the
        // branch on the first commit and moves it afterwards, leaving HEAD
        // (main) untouched.
        ref: `refs/heads/${branch}`,
      })
      notifyCommitted({ docPath: options.docPath, headOid: oid })
      return { ok: true, oid }
    } catch (err) {
      return { ok: false, error: err instanceof Error ? err.message : String(err) }
    }
  })
}

/**
 * ZIP content signature: sorted `name:crc32:uncompressedSize` for every
 * central-directory entry. Re-serializing the same OOXML document changes
 * only archive headers/timestamps, so the signature stays equal; any real
 * edit (text, formatting, media, metadata) changes at least one entry's CRC
 * or size. Returns null for non-ZIP bytes or malformed/zip64 archives.
 */
function zipContentSignature(bytes: Uint8Array): string | null {
  if (bytes.length < 22 || bytes[0] !== 0x50 || bytes[1] !== 0x4b) return null
  const buf = Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  // locate the end-of-central-directory record (comment ≤ 64 KiB)
  const min = Math.max(0, buf.length - 65557)
  let eocd = -1
  for (let i = buf.length - 22; i >= min; i--) {
    if (buf.readUInt32LE(i) === 0x06054b50) {
      eocd = i
      break
    }
  }
  if (eocd < 0) return null
  const entries = buf.readUInt16LE(eocd + 10)
  const cdSize = buf.readUInt32LE(eocd + 12)
  const cdOffset = buf.readUInt32LE(eocd + 16)
  // zip64 sentinels: fall back to byte comparison
  if (entries === 0xffff || cdSize === 0xffffffff || cdOffset === 0xffffffff) return null
  const end = cdOffset + cdSize
  if (cdOffset < 0 || end > buf.length) return null
  const parts: string[] = []
  let p = cdOffset
  for (let n = 0; n < entries; n++) {
    if (p + 46 > end || buf.readUInt32LE(p) !== 0x02014b50) return null
    const crc = buf.readUInt32LE(p + 16)
    const compSize = buf.readUInt32LE(p + 20)
    const uncompSize = buf.readUInt32LE(p + 24)
    const nameLen = buf.readUInt16LE(p + 28)
    const extraLen = buf.readUInt16LE(p + 30)
    const commentLen = buf.readUInt16LE(p + 32)
    if (p + 46 + nameLen > end) return null
    if (compSize === 0xffffffff || uncompSize === 0xffffffff) return null
    const name = buf.subarray(p + 46, p + 46 + nameLen).toString('utf8')
    parts.push(`${name}\u0000${crc}\u0000${uncompSize}`)
    p += 46 + nameLen + extraLen + commentLen
  }
  parts.sort()
  return parts.join('\u0001')
}

/**
 * True when two versions carry the same document content: byte-identical, or
 * the same ZIP/OOXML entry set with identical CRCs and sizes.
 */
function sameDocumentContent(a: Buffer, b: Buffer): boolean {
  if (a.equals(b)) return true
  if (a.length === 0 || b.length === 0) return false
  const sa = zipContentSignature(a)
  if (sa === null) return false
  const sb = zipContentSignature(b)
  return sb !== null && sa === sb
}

/**
 * Public content-equality check (byte equality, or equal OOXML ZIP entries
 * ignoring archive timestamp noise). Used by the versions panel to detect
 * formatting/media-only changes whose extracted text is identical.
 */
export function documentsHaveSameContent(a: Uint8Array, b: Uint8Array): boolean {
  return sameDocumentContent(Buffer.from(a), Buffer.from(b))
}

/** List the versions of one document, newest first. `[]` when unversioned. */
export async function listVersions(
  options: EnsureRepoOptions & { limit?: number },
): Promise<DocVersion[]> {
  const fs = nodeFsClient()
  const gitdir = repoDirFor(options.userDataDir)
  const branch = branchFor(options.docPath)
  const name = repoNameFor(options.docPath)
  const limit = options.limit ?? 200

  try {
    const entries = await git.log({ fs, gitdir, ref: branch, depth: limit })
    const out: DocVersion[] = []
    // The external-mirror badge is a per-document record (globalThis-cached
    // per userDataDir) — populate it on every listed version instead of
    // leaving the UI's `v.externalGit` branch permanently false.
    const mirrorInfo = getExternalMirrorInfo(options.docPath, options.userDataDir)
    // Only the first few entries (the visible top of the timeline) get an
    // exact sizeBytes; reading every blob would decompress the whole
    // document once per version (up to 200× on a large docx) on every
    // list call, and the pane refreshes after each save. Older entries
    // report 0 and the UI hides the size for them.
    const SIZED_LIMIT = 5
    for (const [index, entry] of entries.entries()) {
      let sizeBytes = 0
      if (index < SIZED_LIMIT) {
        try {
          // BH-T: pre-rename commits carry the old in-repo name in their
          // trees — resolve the blob path per commit instead of keying on
          // the current name (which would report size 0 for old versions).
          const filepath = await resolveVersionBlobPath(fs, gitdir, entry.oid, name)
          const blob = await git.readBlob({ fs, gitdir, oid: entry.oid, filepath })
          sizeBytes = blob.blob.byteLength
        } catch {
          sizeBytes = 0
        }
      }
      out.push({
        oid: entry.oid,
        shortOid: entry.oid.slice(0, 7),
        // Display the user-facing message without the machine-readable
        // source trailer.
        message: entry.commit.message.replace(SOURCE_TRAILER, '').trim(),
        ts: new Date(entry.commit.author.timestamp * 1000).toISOString(),
        sizeBytes,
        source: parseSource(entry.commit.message),
        ...(mirrorInfo ? { externalGit: { ...mirrorInfo } } : {}),
      })
    }
    return out
  } catch {
    return []
  }
}

/** Result of comparing the working-tree bytes against the branch HEAD. */
export interface VersionStatus {
  /** True when the branch has no commits yet (no HEAD to compare against). */
  hasHead: boolean
  /** True when the disk bytes differ from the HEAD blob (or no HEAD exists). */
  changed: boolean
  /** oid of the HEAD commit, when it exists. */
  headOid?: string
  /** short oid of the HEAD commit. */
  headShortOid?: string
  /** The HEAD commit message. */
  headMessage?: string
  /** Timestamp of the HEAD commit (ISO string). */
  headTs?: string
}

/**
 * BH-J: status() is polled every 3s while the versions pane is open, and the
 * full comparison reads the HEAD blob (inflate) PLUS the whole disk file.
 * The result is cached per (userDataDir, docPath) and invalidated when HEAD
 * moves or the file's (mtimeMs, size) changes — an idle document then costs
 * two cheap reads (ref + stat) per tick instead of two full ones. Same
 * granularity caveat as the docs-main text caches: two writes inside one
 * millisecond with identical byte length would serve one stale tick —
 * negligible for document saves.
 */
interface StatusCacheEntry {
  headOid: string
  mtimeNs: bigint
  size: bigint
  result: VersionStatus
}
const statusCache = new Map<string, StatusCacheEntry>()
const STATUS_CACHE_MAX = 64

/**
 * Compare the current on-disk bytes of a document against the branch HEAD.
 * Returns whether there are uncommitted changes (dirty state).
 */
export async function status(options: EnsureRepoOptions): Promise<VersionStatus> {
  const fs = nodeFsClient()
  const gitdir = repoDirFor(options.userDataDir)
  const branch = branchFor(options.docPath)
  const name = repoNameFor(options.docPath)

  try {
    const head = await git.resolveRef({ fs, gitdir, ref: branch })
    // Cheap freshness probe: nanosecond mtime + exact size (a millisecond
    // mtime was too coarse: two writes in one ms with the same size served a
    // stale status). A failed stat means the file is gone or unreachable —
    // never cached, handled like a missing file below.
    let probe: { mtimeNs: bigint; size: bigint } | null = null
    try {
      const st = await fsp.stat(options.docPath, { bigint: true })
      probe = { mtimeNs: st.mtimeNs, size: st.size }
    } catch {
      probe = null
    }
    const cacheKey = `${options.userDataDir}\u0000${options.docPath}`
    const cached = statusCache.get(cacheKey)
    if (
      cached &&
      cached.headOid === head &&
      probe !== null &&
      cached.mtimeNs === probe.mtimeNs &&
      cached.size === probe.size
    ) {
      return cached.result
    }
    if (!probe) {
      // File missing: nothing to compare — "unchanged" (prior behaviour).
      return { hasHead: true, changed: false, headOid: head, headShortOid: head.slice(0, 7) }
    }
    const headBlob = await git.readBlob({ fs, gitdir, oid: head, filepath: name })
    // Read current disk bytes asynchronously: status() is polled every 3s
    // while the versions pane is open; a sync read of a multi-hundred-MB
    // document would block the Electron main thread on every tick.
    const diskBytes = Buffer.from(await fsp.readFile(options.docPath))
    // Same content semantics as commit dedup: a ZIP re-serialization with
    // identical entries is not a change; anything else (including media /
    // formatting / metadata) is.
    const changed = !sameDocumentContent(Buffer.from(headBlob.blob), diskBytes)
    // Get commit metadata
    const headCommit = await git.readCommit({ fs, gitdir, oid: head })
    const result: VersionStatus = {
      hasHead: true,
      changed,
      headOid: head,
      headShortOid: head.slice(0, 7),
      // Display message without the machine-readable trailer — same contract
      // as listVersions (BH-W: the pane's HEAD line used to show the raw
      // "[genversion: …]" trailer).
      headMessage: headCommit.commit.message.replace(SOURCE_TRAILER, '').trim(),
      headTs: new Date(headCommit.commit.author.timestamp * 1000).toISOString(),
    }
    statusCache.set(cacheKey, { headOid: head, mtimeNs: probe.mtimeNs, size: probe.size, result })
    while (statusCache.size > STATUS_CACHE_MAX) {
      const oldest = statusCache.keys().next().value
      if (oldest === undefined) break
      statusCache.delete(oldest)
    }
    return result
  } catch {
    // No branch/HEAD yet — everything is "new"
    return { hasHead: false, changed: true }
  }
}

/**
 * Resolve the single blob path inside a version's tree. After a rename the
 * pre-rename commits still carry the OLD in-repo name in their trees, so a
 * name-keyed readBlob fails for them even though the history lists them
 * (BH-T: versions listed but not restorable). Every version tree holds
 * exactly one blob (INV-3), so walking the commit's tree is exact; the
 * caller-supplied name is the fallback for trees we cannot walk.
 */
async function resolveVersionBlobPath(
  fs: ReturnType<typeof nodeFsClient>,
  gitdir: string,
  oid: string,
  fallbackName: string,
): Promise<string> {
  try {
    const commit = await git.readCommit({ fs, gitdir, oid })
    const tree = await git.readTree({ fs, gitdir, oid: commit.commit.tree })
    const entry = tree.tree.find((e) => e.type === 'blob')
    if (entry) return entry.path
  } catch {
    /* fall through to the name-keyed path */
  }
  return fallbackName
}

/**
 * True when `oid` is a commit on this document's history branch. Restores and
 * version diffs must reject oids from another document's branch: the blob
 * lookup walks the commit's tree, so any commit in the shared repository would
 * otherwise be readable under any document path.
 */
export async function versionExistsInHistory(
  options: EnsureRepoOptions & { oid: string },
): Promise<boolean> {
  const fs = nodeFsClient()
  const gitdir = repoDirFor(options.userDataDir)
  const branch = branchFor(options.docPath)
  try {
    const entries = await git.log({ fs, gitdir, ref: branch })
    return entries.some((entry) => entry.oid === options.oid)
  } catch {
    return false
  }
}

/** Read the exact bytes of one version. `null` when the version is gone. */
export async function readVersion(
  options: EnsureRepoOptions & { oid: string },
): Promise<Uint8Array | null> {
  const fs = nodeFsClient()
  const gitdir = repoDirFor(options.userDataDir)
  const name = repoNameFor(options.docPath)
  try {
    const filepath = await resolveVersionBlobPath(fs, gitdir, options.oid, name)
    const blob = await git.readBlob({ fs, gitdir, oid: options.oid, filepath })
    return blob.blob
  } catch {
    return null
  }
}

/**
 * Retention: drop versions older than `maxAgeMs` or beyond `maxVersions`,
 * keeping at least the newest `keepNewest` and the oldest `keepOldest`.
 *
 * Moving the branch ref alone cannot drop history — the ancestors of the new
 * head stay reachable through their parent chain — so pruning rebuilds the
 * surviving window as a fresh chain of commits (one per surviving version,
 * original trees and author timestamps preserved, new oids) and points the
 * branch at its head. The old commits become unreachable and `gcRepo`
 * collects them.
 */
export async function pruneVersions(
  options: EnsureRepoOptions & {
    maxAgeMs: number
    maxVersions: number
    keepNewest?: number
    keepOldest?: number
    /**
     * Batch-drop hint used by versionCommit: once over maxVersions, drop up
     * to this many extra versions in the same rebuild. Every prune rebuilds
     * the surviving commit chain (new oids), so dropping a whole batch keeps
     * oids stable for the next N saves instead of churning the entire
     * timeline on every single save once the cap is reached.
     */
    batchDrop?: number
  },
): Promise<{ removed: number }> {
  const fs = nodeFsClient()
  const gitdir = repoDirFor(options.userDataDir)
  const branch = branchFor(options.docPath)
  const keepNewest = options.keepNewest ?? 20
  const keepOldest = options.keepOldest ?? 1

  return withRepoLock(gitdir, async () => {
    try {
      const entries = await git.log({ fs, gitdir, ref: branch })
      if (entries.length <= keepNewest + keepOldest) return { removed: 0 }
      const cutoff = Date.now() - options.maxAgeMs
      // maxVersions caps the kept count; keepOldest is an absolute floor that
      // the cap cannot cut below (the oldest version always survives).
      // batchDrop only applies when the version cap itself is exceeded.
      const overCap = entries.length > options.maxVersions
      const batchDrop = overCap ? Math.max(0, options.batchDrop ?? 0) : 0
      const kept = Math.max(Math.min(options.maxVersions, entries.length) - batchDrop, keepOldest)
      let survivors = entries.slice(0, kept)
      // BH-S: keepOldest is an absolute floor — the TRUE oldest entries (the
      // base) must survive even when maxVersions truncates the window. The
      // age filter below only protected the last survivor of the already
      // truncated window, so once history exceeded maxVersions the "base"
      // silently slid forward with every prune (the document's first version
      // was lost). Append the oldest keepOldest entries when they fall
      // outside the window; the total stays ≤ maxVersions + keepOldest.
      if (keepOldest > 0 && survivors.length < entries.length) {
        for (let k = entries.length - keepOldest; k < entries.length; k++) {
          if (!survivors.some((s) => s.oid === entries[k]!.oid)) survivors.push(entries[k]!)
        }
      }
      // Age-based trimming inside the newest window, never below keepNewest.
      // The keepOldest floor protects the oldest keepOldest entries (the base
      // tail): keepOldest is an absolute floor and age must not cut it.
      const floorStart = survivors.length - keepOldest
      const ageTrimmed = survivors.filter(
        (entry, index) =>
          index < keepNewest ||
          index >= floorStart ||
          entry.commit.author.timestamp * 1000 >= cutoff,
      )
      if (ageTrimmed.length >= Math.min(keepNewest, kept)) survivors = ageTrimmed
      // Nothing was trimmed → the rebuild would rewrite every commit for
      // new oids with zero gain (churn: up to 50 writeCommit per save once
      // history passes keepNewest+keepOldest). Skip it.
      if (survivors.length === entries.length) return { removed: 0 }
      const newHead = survivors[survivors.length - 1]
      if (!newHead || !entries[0] || newHead.oid === entries[0].oid) return { removed: 0 }
      // Rebuild the window oldest→newest as a fresh chain: same trees and
      // author timestamps, new oids, so the branch head's ancestry is exactly
      // the surviving versions and everything older becomes unreachable.
      //
      // ATOMICITY (BH-D): writeCommit only touches the object database, never
      // a ref — so the whole chain is built first, and the branch moves with a
      // single force-writeRef swap at the end. A crash anywhere in the build
      // loop leaves the old ref (and the old history) fully intact; only the
      // built-but-unreferenced commits become gc-able orphans. The previous
      // implementation deleted the ref up front and writeRef'd after every
      // commit, so a mid-chain crash truncated the history to whatever was
      // written before the failure (regression test: prune-atomicity.test.ts).
      let parent: string | undefined
      for (const entry of [...survivors].reverse()) {
        const author = entry.commit.author
        parent = await git.writeCommit({
          fs,
          gitdir,
          commit: {
            message: entry.commit.message,
            tree: entry.commit.tree,
            parent: parent ? [parent] : [],
            author,
            committer: author,
          },
        })
      }
      if (!parent) return { removed: 0 }
      await git.writeRef({
        fs,
        gitdir,
        ref: `refs/heads/${branch}`,
        value: parent,
        force: true,
      })
      return { removed: entries.length - survivors.length }
    } catch {
      return { removed: 0 }
    }
  })
}

/**
 * Deletes ONE version from a document's history (2026-12-25 design, interview
 * decisions): a real deletion — the surviving chain is rebuilt without the
 * target commit using the exact atomicity pattern of pruneVersions (BH-D: the
 * whole chain is built first, the branch moves with a single force-writeRef,
 * so a crash anywhere leaves the old history intact). The deleted commit
 * becomes unreachable and gcRepo reclaims its bytes.
 *
 * Protection: the base (oldest) version never deletes — the keepOldest floor
 * of retention is an explicit user intent here too; history can never become
 * empty through the panel.
 *
 * Cost, accepted by design: versions NEWER than the deletion point get new
 * oids (their parent changed); older versions keep their oids (their rebuild
 * is byte-identical, down to the preserved author/committer timestamps).
 *
 * The external mirror is deliberately NOT touched: the external repository
 * may be shared or already pushed, and rewriting its branch from here would
 * be dangerous. The UI says so in the confirm dialog.
 */
export async function deleteVersion(options: EnsureRepoOptions & { oid: string }): Promise<{
  ok: boolean
  reason?: 'not-found' | 'base-protected' | 'no-branch'
  newHeadOid?: string
}> {
  const fs = nodeFsClient()
  const gitdir = repoDirFor(options.userDataDir)
  const branch = branchFor(options.docPath)
  return withRepoLock(gitdir, async () => {
    try {
      let entries
      try {
        entries = await git.log({ fs, gitdir, ref: branch })
      } catch {
        return { ok: false, reason: 'no-branch' }
      }
      if (entries.length === 0) return { ok: false, reason: 'no-branch' }
      const idx = entries.findIndex((e) => e.oid === options.oid)
      if (idx < 0) return { ok: false, reason: 'not-found' }
      // base floor: the oldest entry (last in newest-first order) never deletes
      if (idx === entries.length - 1) return { ok: false, reason: 'base-protected' }
      const survivors = entries.filter((_, i) => i !== idx)
      // Rebuild oldest→newest: same trees, messages and author/committer
      // timestamps, new oids; the branch moves only with the final force-ref.
      let parent: string | undefined
      for (const entry of [...survivors].reverse()) {
        const author = entry.commit.author
        parent = await git.writeCommit({
          fs,
          gitdir,
          commit: {
            message: entry.commit.message,
            tree: entry.commit.tree,
            parent: parent ? [parent] : [],
            author,
            committer: author,
          },
        })
      }
      // unreachable while the base floor holds (survivors ≥ 1), kept as a
      // type-level guard
      if (!parent) return { ok: false, reason: 'not-found' }
      await git.writeRef({
        fs,
        gitdir,
        ref: `refs/heads/${branch}`,
        value: parent,
        force: true,
      })
      return { ok: true, newHeadOid: parent }
    } catch {
      return { ok: false }
    }
  })
}

/** `<yyyy-MM-dd HH-mm-ss>` local-time stamp for export file names */
function fileStamp(d: Date): string {
  const p = (n: number): string => String(n).padStart(2, '0')
  return (
    `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} ` +
    `${p(d.getHours())}-${p(d.getMinutes())}-${p(d.getSeconds())}`
  )
}

/** Windows/zip-safe file name: forbidden characters and trailing dots/spaces.
 *  Char-code filter instead of a control-character regex — eslint
 *  no-control-regex rejects literal control escapes in patterns. */
function sanitizeArchiveName(name: string): string {
  let out = ''
  for (const ch of name) {
    const code = ch.codePointAt(0)!
    out += code < 0x20 || '<>:"/\\|?*'.includes(ch) ? '_' : ch
  }
  return out.replace(/[. ]+$/, '')
}

/**
 * Exports the document's FULL version history as a zip archive: one file per
 * version plus a manifest.json mapping versions to archive files (design:
 * docs/versions-export-design.md, interview decisions 2026-12-25 — whole
 * history, manifest with oid/source/ts/size/message/document path).
 *
 * Runs under the repo lock so the exported snapshot cannot interleave with a
 * commit or a prune. A version whose blob is unreadable (unreachable after a
 * gc, damaged store) is skipped and recorded in the manifest `errors` — the
 * rest still export. Never throws: a damaged store returns { ok: false }
 * (the package failure policy), and `no-history` covers the empty case.
 */
export async function exportHistory(
  options: EnsureRepoOptions & { zipPath: string },
): Promise<{ ok: boolean; versions?: number; error?: string }> {
  const fs = nodeFsClient()
  const gitdir = repoDirFor(options.userDataDir)
  const branch = branchFor(options.docPath)
  const name = repoNameFor(options.docPath)
  return withRepoLock(gitdir, async () => {
    try {
      let entries
      try {
        entries = await git.log({ fs, gitdir, ref: branch })
      } catch {
        return { ok: false, error: 'no-history' }
      }
      if (entries.length === 0) return { ok: false, error: 'no-history' }
      const ext = extname(options.docPath)
      const zip = new JSZip()
      const versions: Array<{
        oid: string
        shortOid: string
        ts: string
        source: string
        sizeBytes: number
        message: string
        file: string
      }> = []
      const errors: Array<{ oid: string; error: string }> = []
      const used = new Set<string>()
      for (const entry of entries) {
        const stamp = fileStamp(new Date(entry.commit.author.timestamp * 1000))
        const short = entry.oid.slice(0, 7)
        // unique names inside one archive; forbidden characters first
        let file = sanitizeArchiveName(`${stamp}_${short}${ext}`)
        for (let n = 2; used.has(file); n++) {
          file = sanitizeArchiveName(`${stamp}_${short}-${n}${ext}`)
        }
        used.add(file)
        try {
          // BH-T pattern: resolve the blob path through the commit's own tree
          const filepath = await resolveVersionBlobPath(fs, gitdir, entry.oid, name)
          const blob = await git.readBlob({ fs, gitdir, oid: entry.oid, filepath })
          zip.file(file, Buffer.from(blob.blob))
          versions.push({
            oid: entry.oid,
            shortOid: short,
            ts: new Date(entry.commit.author.timestamp * 1000).toISOString(),
            source: parseSource(entry.commit.message),
            sizeBytes: blob.blob.byteLength,
            message: entry.commit.message.replace(SOURCE_TRAILER, '').trim(),
            file,
          })
        } catch (err) {
          errors.push({ oid: entry.oid, error: String(err) })
        }
      }
      const manifest = {
        format: 'genoffice-versions-v1',
        document: options.docPath,
        exportedAt: new Date().toISOString(),
        versions,
        errors,
      }
      zip.file('manifest.json', JSON.stringify(manifest, null, 2))
      const buf = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })
      writeFileSync(options.zipPath, buf)
      return { ok: true, versions: versions.length }
    } catch (err) {
      return { ok: false, error: String(err) }
    }
  })
}

/**
 * Remotes configured in an external repository's .git/config (names only).
 * Plain config parsing — isomorphic-git exposes no remote listing. A repo
 * whose .git is a file (linked worktree) reads as "no remotes": v1 covers
 * regular repositories, which is what findExternalGitRepo finds.
 */
export async function listExternalRemotes(repoRoot: string): Promise<string[]> {
  try {
    const raw = await fsp.readFile(join(repoRoot, '.git', 'config'), 'utf8')
    const names: string[] = []
    const re = /^\[remote\s+"([^"]+)"\s*\]$/gm
    let m: RegExpExecArray | null
    while ((m = re.exec(raw)) !== null) names.push(m[1]!)
    return names
  } catch {
    return []
  }
}

/** The URL configured for one remote, null when the remote is unknown. */
async function getRemoteUrl(gitdir: string, remote: string): Promise<string | null> {
  try {
    const raw = await fsp.readFile(join(gitdir, 'config'), 'utf8')
    const escaped = remote.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
    const section = new RegExp(`\\[remote\\s+"${escaped}"\\s*\\]([\\s\\S]*?)(?=\\n\\[|$)`).exec(raw)
    if (!section) return null
    const url = /^\s*url\s*=\s*(.+?)\s*$/m.exec(section[1]!)
    return url ? url[1]! : null
  } catch {
    return null
  }
}

/** Branches of the external repository that carry GenOffice mirrors. */
export async function listMirrorBranches(repoRoot: string): Promise<string[]> {
  const fs = nodeFsClient()
  const gitdir = join(repoRoot, '.git')
  try {
    const branches = await git.listBranches({ fs, gitdir })
    return branches.filter((b) => b.startsWith('genoffice/'))
  } catch {
    return []
  }
}

/**
 * The URL configured for one remote of the external repository (null when
 * the remote is unknown or the config is unreadable). The shell uses it to
 * pick an HTTPS remote for the sync transport and to key the session
 * credential cache.
 */
export async function getRemoteUrlFor(repoRoot: string, remote: string): Promise<string | null> {
  return getRemoteUrl(join(repoRoot, '.git'), remote)
}

/** Is `ancestorOid` an ancestor of `descendantOid` (linear walk, capped)? */
async function isAncestorCommit(
  fs: FsClient,
  gitdir: string,
  ancestorOid: string,
  descendantOid: string,
): Promise<boolean> {
  let oid: string | undefined = descendantOid
  for (let i = 0; i < 1000 && oid; i++) {
    if (oid === ancestorOid) return true
    const commit = await git.readCommit({ fs, gitdir, oid })
    oid = commit.commit.parent?.[0]
  }
  return false
}

/** Result of a full mirror sync (push all + fetch + fast-forward locals). */
export interface MirrorSyncResult {
  ok: boolean
  pushed?: string[]
  /** local branches fast-forwarded to the fetched remote state */
  pulled?: string[]
  /** branches skipped: local and remote diverged (never merged or rewritten) */
  diverged?: string[]
  error?: string
}

/**
 * Full mirror sync with the external repository's remote (design:
 * docs/versions-git-sync-design.md, round-5 interview 2026-12-25):
 *
 * 1. push every `genoffice/*` branch (non-force — a rejected branch is
 *    reported, never fought);
 * 2. fetch the remote;
 * 3. fast-forward the local mirror branches from the fetched remote refs —
 *    ONLY when the local branch is a strict ancestor of the remote one;
 *    diverged branches are reported, never merged or rewritten (the local
 *    mirror may carry commits this machine has not pushed yet).
 *
 * `onAuth` is invoked by the transport when the remote demands credentials
 * (HTTPS 401): the shell main prompts and caches per session. One branch's
 * push failure never sinks the rest.
 */
export async function syncMirrorBranches(options: {
  repoRoot: string
  remote: string
  onAuth?: () => Promise<{ username: string; password: string } | null>
}): Promise<MirrorSyncResult> {
  const fs = nodeFsClient()
  const gitdir = join(options.repoRoot, '.git')
  try {
    const branches = await listMirrorBranches(options.repoRoot)
    const onAuth = options.onAuth
    const pushed: string[] = []
    const pushErrors: string[] = []
    for (const branch of branches) {
      try {
        await git.push({
          fs,
          http,
          gitdir,
          remote: options.remote,
          ref: `refs/heads/${branch}`,
          onAuth: onAuth as never,
        })
        pushed.push(branch)
      } catch (err) {
        pushErrors.push(`${branch}: ${String(err)}`)
      }
    }
    try {
      await git.fetch({ fs, http, gitdir, remote: options.remote, onAuth: onAuth as never })
    } catch (err) {
      return {
        ok: false,
        pushed,
        diverged: [],
        error: `fetch: ${String(err)}`,
      }
    }
    const pulled: string[] = []
    const diverged: string[] = []
    for (const branch of branches) {
      try {
        const localOid = await git.resolveRef({ fs, gitdir, ref: `refs/heads/${branch}` })
        let remoteOid: string
        try {
          remoteOid = await git.resolveRef({
            fs,
            gitdir,
            ref: `refs/remotes/${options.remote}/${branch}`,
          })
        } catch {
          continue // the remote does not carry this branch yet
        }
        if (remoteOid === localOid) continue
        if (await isAncestorCommit(fs, gitdir, localOid, remoteOid)) {
          // the ancestor walk above IS the fast-forward guarantee — isomorphic-
          // git's writeRef force:false rejects ANY existing ref (no ff check),
          // so the overwrite needs force:true; diverged branches never reach it
          await git.writeRef({
            fs,
            gitdir,
            ref: `refs/heads/${branch}`,
            value: remoteOid,
            force: true,
          })
          pulled.push(branch)
        } else {
          diverged.push(branch)
        }
      } catch {
        diverged.push(branch)
      }
    }
    return {
      ok: pushErrors.length === 0,
      pushed,
      pulled,
      diverged,
      // a rejected branch is reported even when the others went through —
      // the UI surfaces "N branches failed", never a silent partial success
      ...(pushErrors.length > 0 ? { error: pushErrors.join('; ') } : {}),
    }
  } catch (err) {
    return { ok: false, error: String(err) }
  }
}

/**
 * Full garbage collection of the version store, equivalent of `git gc`:
 *
 * 1. Walk every branch, collect the reachable object set (commits, trees,
 *    blobs). Objects outside this set are unreachable — prune/rename left
 *    them behind — and are deleted.
 * 2. Pack the reachable objects into one packfile and delete the loose
 *    copies that are now inside it.
 * 3. Drop stale entries from version-map.json (paths whose branch is gone).
 *
 * isomorphic-git has no `gc` command; this is the equivalent for size
 * control. Never throws. The `minLooseBytes` threshold lets the hourly timer
 * skip the walk entirely while the store is small, so the (O(branches))
 * scan never runs for nothing.
 */
export async function gcRepo(
  userDataDir: string,
  options: { minLooseBytes?: number } = {},
): Promise<boolean> {
  const fs = nodeFsClient()
  const gitdir = repoDirFor(userDataDir)
  const minLooseBytes = options.minLooseBytes ?? 8 * 1024 * 1024
  // Serialize against commits: a save landing between the reachability scan
  // and deleteAllLooseObjects would have its fresh loose objects deleted,
  // leaving branch refs pointing at missing commits (silent history loss).
  return withRepoLock(gitdir, async () => {
    try {
      // Cheap gate: total size of loose objects. A store below the threshold
      // does not need a gc pass; the hourly timer calls this and bails out here.
      const looseBytes = await looseObjectBytes(gitdir)
      if (looseBytes < minLooseBytes) return false

      const reachable = new Set<string>()
      let branches: string[] = []
      try {
        branches = await git.listBranches({ fs, gitdir })
      } catch {
        branches = []
      }
      for (const branch of branches) {
        try {
          const entries = await git.log({ fs, gitdir, ref: branch })
          for (const entry of entries) {
            reachable.add(entry.oid)
            reachable.add(entry.commit.tree)
            try {
              const tree = await git.readTree({ fs, gitdir, oid: entry.commit.tree })
              for (const ent of tree.tree) reachable.add(ent.oid)
            } catch {
              /* tree unreadable: skip its blobs */
            }
          }
        } catch {
          /* branch unreadable: skip */
        }
      }
      if (reachable.size === 0) return false

      // 1. pack the reachable set. packObjects writes the .pack but no .idx;
      //    indexPack reads the .pack back and writes the matching .idx (the
      //    same pair git produces). Without the .idx neither git nor
      //    isomorphic-git can read the packed objects.
      const oids = [...reachable].sort()
      const { filename } = await git.packObjects({ fs, gitdir, oids, write: true })
      await git.indexPack({ fs, gitdir, dir: gitdir, filepath: join('objects', 'pack', filename) })
      // 2. BH-O: the fresh pack now covers every reachable object, so the
      //    packs from previous gc passes are fully redundant — and would
      //    otherwise accumulate one pack per run (hourly timer × session
      //    length = unbounded store growth). Delete them, but only now: if
      //    pack/idx failed above, the catch returns with the old packs intact.
      await deleteStalePacks(gitdir, filename)
      // 3. delete every loose object: the reachable ones are now inside the
      //    pack, the unreachable ones are orphans from prune/rename. Deleting
      //    all loose objects is safe because the pack + refs cover everything
      //    reachable; anything left is dead weight.
      await deleteAllLooseObjects(gitdir)
      // 4. prune stale version-map entries
      pruneVersionMap(userDataDir, branches)
      return true
    } catch {
      return false
    }
  })
}

/** Total byte size of all loose objects under `<gitdir>/objects/xx/`. */
async function looseObjectBytes(gitdir: string): Promise<number> {
  const objectsDir = join(gitdir, 'objects')
  let total = 0
  let prefixes: string[]
  try {
    prefixes = await fsp.readdir(objectsDir)
  } catch {
    return 0
  }
  for (const prefix of prefixes) {
    if (!/^[0-9a-f]{2}$/.test(prefix)) continue
    let names: string[]
    try {
      names = await fsp.readdir(join(objectsDir, prefix))
    } catch {
      continue
    }
    for (const name of names) {
      try {
        const st = await fsp.stat(join(objectsDir, prefix, name))
        total += st.size
      } catch {
        /* vanished mid-scan */
      }
    }
  }
  return total
}

/** Delete every loose object under `<gitdir>/objects/xx/`. */
async function deleteAllLooseObjects(gitdir: string): Promise<void> {
  const objectsDir = join(gitdir, 'objects')
  let prefixes: string[]
  try {
    prefixes = await fsp.readdir(objectsDir)
  } catch {
    return
  }
  for (const prefix of prefixes) {
    if (!/^[0-9a-f]{2}$/.test(prefix)) continue
    let names: string[]
    try {
      names = await fsp.readdir(join(objectsDir, prefix))
    } catch {
      continue
    }
    for (const name of names) {
      try {
        await fsp.unlink(join(objectsDir, prefix, name))
      } catch {
        /* locked or vanished: next gc pass retries */
      }
    }
  }
}

/**
 * Delete the pack files (and their indexes) left by previous gc passes.
 * Called only AFTER the fresh pack and its .idx are on disk, so a failure
 * anywhere before that point keeps the old packs — the store never loses
 * its objects to this cleanup (BH-O).
 */
async function deleteStalePacks(gitdir: string, keepFilename: string): Promise<void> {
  const packDir = join(gitdir, 'objects', 'pack')
  let names: string[]
  try {
    names = await fsp.readdir(packDir)
  } catch {
    return
  }
  const keepIdx = keepFilename.replace(/\.pack$/, '.idx')
  for (const name of names) {
    if (name === keepFilename || name === keepIdx) continue
    if (!name.endsWith('.pack') && !name.endsWith('.idx')) continue
    try {
      await fsp.unlink(join(packDir, name))
    } catch {
      /* locked or vanished: next gc pass retries */
    }
  }
}

/**
 * Drop version-map entries whose branch no longer exists in the repo.
 * listBranches returns names without the `refs/heads/` prefix, so the stored
 * `doc/<hash>` values compare against the bare branch name directly.
 */
function pruneVersionMap(userDataDir: string, branches: string[]): void {
  const map = readVersionMap(userDataDir)
  const live = new Set(branches)
  let changed = false
  for (const path of Object.keys(map)) {
    if (!live.has(map[path]!)) {
      delete map[path]
      changed = true
    }
  }
  if (changed) writeVersionMap(userDataDir, map)
}

/**
 * Machine-readable source trailer appended to every commit message, so the
 * source survives user-edited messages ("before restore" must not be
 * relabeled `restore` by substring matching). Format:
 * `<user message>\n\n[genversion: <source>]`. Legacy commits without the
 * trailer fall back to keyword matching.
 */
const SOURCE_TRAILER = /\n*\[genversion: (manual|autosave|ai|convert|restore|base|commit)\]\s*$/

function appendSourceTrailer(message: string | undefined, source: VersionSource): string {
  const trailer = `\n\n[genversion: ${source}]`
  const base = message || source
  // Idempotent: never double-append (commitVersion may re-message on prune).
  return SOURCE_TRAILER.test(base) ? base : base + trailer
}

function parseSource(message: string): VersionSource {
  const trailer = message.match(SOURCE_TRAILER)
  if (trailer) return trailer[1] as VersionSource
  // Legacy fallback for commits made before trailers existed. PREFIX match,
  // not substring: legacy messages were the bare source label ('manual save',
  // 'ai-run', 'autosave', …). Substring matching mislabeled any message whose
  // text merely contained a keyword — e.g. a rename commit's absolute path
  // (C:\Users\base\…) parsed as `base`, or "explain why ai erred" as `ai`
  // (BH-I/BH-R).
  const known: VersionSource[] = [
    'manual',
    'autosave',
    'ai',
    'convert',
    'restore',
    'base',
    'commit',
  ]
  const lower = message.trim().toLowerCase()
  const hit = known.find(
    (source) =>
      lower === source || lower.startsWith(`${source} `) || lower.startsWith(`${source}-`),
  )
  return hit ?? 'manual'
}

// ────────────────────────────────────────────────────────────
// Universal save hook (used by every GenOffice app)
// ────────────────────────────────────────────────────────────

/** Retention policy applied after every commit. */
export const VERSION_RETENTION = {
  maxVersions: 50,
  maxAgeMs: 30 * 24 * 60 * 60 * 1000, // 30 days
  keepNewest: 20, // always keep the newest 20 regardless of age
  keepOldest: 1, // the base version (first open) never drops
} as const

/**
 * In-flight versionCommit chains, so the quit path can drain them (BH-P):
 * versionCommit is fire-and-forget by design (a save must never wait on git),
 * but a quit landing milliseconds after a save could otherwise cut the tail of
 * the ensureRepo→commit→prune→mirror chain and lose the version the user just
 * saved. The close guard flushes before the window closes.
 */
const inFlightCommits = new Set<Promise<unknown>>()

/**
 * Wait (up to `timeoutMs`) for every in-flight versionCommit chain to settle.
 * Best-effort: never throws, never blocks longer than the timeout.
 */
export async function flushVersionCommits(timeoutMs = 5000): Promise<void> {
  if (inFlightCommits.size === 0) return
  const pending = [...inFlightCommits]
  await Promise.race([
    Promise.allSettled(pending),
    new Promise<void>((resolve) => {
      const t = setTimeout(resolve, timeoutMs)
      t.unref?.()
    }),
  ])
}

/**
 * Fire-and-forget: commit the bytes that just landed on disk as a new version
 * of the document, then prune to the retention window. Every app calls this
 * after a successful write; it never throws and never blocks the save.
 *
 * `isEncrypted` lets each app skip its own ciphertext format (docx password,
 * xlsx encryption, pdf encryption) — a version of ciphertext could never be
 * restored through the editor.
 *
 * When the document lives inside an external git repository (the folder or
 * any parent has a `.git`), the version is also committed to that repository
 * on its own branch `genoffice/<doc-slug>`, so the document's history is
 * visible to the team's existing git workflow (git log, blame, GUI clients).
 * The mirror never touches the user's working tree or current branch; it is
 * best-effort and silent on failure.
 */
/**
 * Hard cap on the bytes a single version commit may carry (matches the docs
 * save path's MAX_OPEN_BYTES). versionCommit is called from every app's save
 * pipeline; sheets and slides additionally READ THE WHOLE FILE BACK from
 * disk to commit it, so an unbounded commit on a 500 MB workbook would spike
 * the main process memory for a best-effort feature. Past the cap the commit
 * is skipped (with a warn — telemetry) and the document simply has no version
 * for that save; history continuity is more important than one giant snapshot.
 */
export const VERSION_MAX_COMMIT_BYTES = 512 * 1024 * 1024

export function versionCommit(
  userDataDir: string,
  docPath: string,
  bytes: Uint8Array,
  source: VersionSource,
  isEncrypted: () => boolean = () => false,
  message?: string,
): void {
  if (isEncrypted()) return
  if (bytes.byteLength > VERSION_MAX_COMMIT_BYTES) {
    console.warn(
      `[doc-versioning] skipping version commit for ${docPath}: ${bytes.byteLength} bytes exceeds the ${VERSION_MAX_COMMIT_BYTES}-byte cap`,
    )
    return
  }
  const chain = ensureRepo({ userDataDir, docPath })
    .then(async () => {
      await commitVersion({
        userDataDir,
        docPath,
        bytes,
        source,
        // exactOptionalPropertyTypes (sheets tsconfig): omit undefined keys
        ...(message !== undefined ? { message } : {}),
      })
      // Retention runs after each commit so the store never grows unbounded.
      // Once past maxVersions, prune in batches: each prune rebuilds the
      // surviving commit chain (new oids), and rewriting the whole timeline on
      // every single save made oids "jump" constantly (and invalidated any
      // selected diff/restore target).
      await pruneVersions({
        userDataDir,
        docPath,
        maxAgeMs: VERSION_RETENTION.maxAgeMs,
        maxVersions: VERSION_RETENTION.maxVersions,
        keepNewest: VERSION_RETENTION.keepNewest,
        keepOldest: VERSION_RETENTION.keepOldest,
        batchDrop: Math.min(
          10,
          Math.max(0, VERSION_RETENTION.maxVersions - VERSION_RETENTION.keepNewest),
        ),
      }).catch(() => undefined)
      // Mirror into an external git repository when the document lives in one
      // AND the user opted in (default: off — GenOffice never writes into a
      // repository without explicit consent). Awaited inside the chain so the
      // quit drain (flushVersionCommits) covers it too.
      if (isExternalMirrorEnabled(userDataDir)) {
        const repoRoot = findExternalGitRepo(docPath)
        if (repoRoot) {
          await mirrorToExternalGit(docPath, bytes, source)
            .then((result) => {
              if (result.ok) recordExternalMirror(userDataDir, docPath, repoRoot)
            })
            .catch(() => undefined)
        }
      }
    })
    .catch(() => undefined)
  inFlightCommits.add(chain)
  void chain.finally(() => inFlightCommits.delete(chain))
}

// ────────────────────────────────────────────────────────────
// External mirror record (so the UI can show mirrored versions)
// ────────────────────────────────────────────────────────────

/**
 * path → { repoRoot, branch } of the last successful external mirror,
 * PER userData directory. Persisted to `<userDataDir>/external-mirror-records.json`
 * so the "mirrored" badge survives an app restart: an in-memory-only map lost
 * every record on exit, and already-mirrored documents showed no badge.
 * The map per userDataDir is loaded lazily on first access and written on
 * every record. (BH-A: a single global map leaked records across profiles —
 * a record loaded for one userDataDir was returned for another.)
 */
const MIRROR_RECORDS_FILE = 'external-mirror-records.json'
const externalMirrorRecords = new Map<string, Map<string, { repoRoot: string; branch: string }>>()

function mirrorRecordsFor(userDataDir: string): Map<string, { repoRoot: string; branch: string }> {
  let records = externalMirrorRecords.get(userDataDir)
  if (!records) {
    records = loadMirrorRecords(userDataDir)
    externalMirrorRecords.set(userDataDir, records)
  }
  return records
}

function loadMirrorRecords(userDataDir: string): Map<string, { repoRoot: string; branch: string }> {
  try {
    const raw = readFileSync(join(userDataDir, MIRROR_RECORDS_FILE), 'utf8')
    const parsed = JSON.parse(raw) as Record<string, { repoRoot: string; branch: string }>
    return new Map(Object.entries(parsed))
  } catch {
    return new Map()
  }
}

function saveMirrorRecords(userDataDir: string): void {
  try {
    mkdirSync(userDataDir, { recursive: true })
    const obj: Record<string, { repoRoot: string; branch: string }> = {}
    for (const [k, v] of mirrorRecordsFor(userDataDir)) obj[k] = v
    writeFileSync(join(userDataDir, MIRROR_RECORDS_FILE), JSON.stringify(obj, null, 2), 'utf8')
  } catch {
    // best-effort: losing the badge file only costs the external-git badge
  }
}

function recordExternalMirror(userDataDir: string, docPath: string, repoRoot: string): void {
  mirrorRecordsFor(userDataDir).set(docPath, { repoRoot, branch: externalMirrorBranch(docPath) })
  saveMirrorRecords(userDataDir)
}

// ────────────────────────────────────────────────────────────
// External mirror setting (persisted per userData directory)
// ────────────────────────────────────────────────────────────

const MIRROR_SETTING_FILE = 'external-git-mirror.json'

/**
 * Whether external-git mirroring is enabled. Persisted as `{ enabled }` in
 * `<userDataDir>/external-git-mirror.json`; defaults to disabled so GenOffice
 * never writes into a repository the user did not opt into.
 */
export function isExternalMirrorEnabled(userDataDir: string): boolean {
  try {
    const raw = readFileSync(join(userDataDir, MIRROR_SETTING_FILE), 'utf8')
    return (JSON.parse(raw) as { enabled?: boolean }).enabled === true
  } catch {
    return false
  }
}

export function setExternalMirrorEnabled(userDataDir: string, enabled: boolean): void {
  mkdirSync(userDataDir, { recursive: true })
  writeFileSync(
    join(userDataDir, MIRROR_SETTING_FILE),
    JSON.stringify({ enabled }, null, 2) + '\n',
    'utf8',
  )
}

/** The external-git mirror info for a document, when it was mirrored at least once. */
export function getExternalMirrorInfo(
  docPath: string,
  userDataDir?: string,
): { repoRoot: string; branch: string } | null {
  // Without a userDataDir there is no profile to look the record up in —
  // returning another profile's record would be the BH-A leak.
  if (!userDataDir) return null
  return mirrorRecordsFor(userDataDir).get(docPath) ?? null
}

// ────────────────────────────────────────────────────────────
// External git integration
// ────────────────────────────────────────────────────────────

/** Cached result of the external-repo lookup per directory. */
const externalRepoCache = new Map<string, string | null>()

/**
 * Walk up from `docPath` looking for a `.git` directory (or file, for
 * worktrees/submodules). Returns the repository root, or null when the
 * document is outside any git repository. The result is cached per directory
 * so the hourly/commit-time lookup stays cheap.
 */
export function findExternalGitRepo(docPath: string): string | null {
  let dir = dirname(docPath)
  // Directories walked so far on this lookup — when a root is found they all
  // resolve to it, so they get cached too (the previous version claimed this
  // in a comment but only cached the root, making sibling lookups re-walk).
  const walked: string[] = []
  // Bound the walk: a document can never be deeper than this in practice.
  for (let i = 0; i < 32; i++) {
    const cached = externalRepoCache.get(dir)
    if (cached !== undefined) return cached
    if (existsSync(join(dir, '.git'))) {
      externalRepoCache.set(dir, dir)
      for (const d of walked) externalRepoCache.set(d, dir)
      return dir
    }
    walked.push(dir)
    // Negative results are deliberately NOT cached: a repository created
    // mid-session must be discoverable on the next save without a restart
    // (invalidateExternalGitCache covers the explicit-invalidation case).
    const parent = dirname(dir)
    if (parent === dir) break
    dir = parent
  }
  return null
}

/** Invalidate the cached lookup (e.g. after a repository is created/deleted). */
export function invalidateExternalGitCache(): void {
  externalRepoCache.clear()
}

/** Branch name the mirror commits to inside the external repository. */
export function externalMirrorBranch(docPath: string): string {
  const name = basename(docPath)
  // BH-Q: the character class must match repoNameFor's (\u0400-\u04ff covers
  // ALL Cyrillic — Ukrainian і/ї/є/ў, Belarusian ў — which the old а-яё range
  // silently dropped into '-'), so the internal and mirror slugs stay in sync.
  const slug =
    name
      .toLowerCase()
      .replace(/[^a-z0-9\u0400-\u04ff]+/g, '-')
      .replace(/^-+|-+$/g, '')
      .slice(0, 40) || 'doc'
  const hash = createHash('sha1').update(docPath).digest('hex').slice(0, 8)
  return `genoffice/${slug}-${hash}`
}

/**
 * Commit `bytes` to the external git repository that contains `docPath`, on
 * the mirror branch `genoffice/<slug>-<hash>`. The user's working tree and
 * current branch are never touched: the commit is written directly into the
 * object database and the branch ref is moved. Best-effort — any failure is
 * swallowed (the internal store already has the version).
 *
 * Nested paths (the document lives in subdirectories of the repository) are
 * handled by building the tree level by level: isomorphic-git's writeTree
 * rejects a single entry whose path contains a slash, so each directory
 * component becomes its own tree object referencing the next level down.
 */
export async function mirrorToExternalGit(
  docPath: string,
  bytes: Uint8Array,
  source: VersionSource,
): Promise<{ ok: boolean; error?: string }> {
  const repoRoot = findExternalGitRepo(docPath)
  if (!repoRoot) return { ok: false, error: 'not in a git repository' }
  const gitdir = join(repoRoot, '.git')
  const fs = nodeFsClient()
  const branch = externalMirrorBranch(docPath)
  const relPath = relative(repoRoot, docPath).split('\\').join('/')

  // Serialize against other mirrors into the same external repository: two
  // concurrent saves would otherwise both read the same mirror head and
  // orphan one of the mirror commits.
  return withRepoLock(gitdir, async () => {
    try {
      // Dedup: skip when the mirror branch head already holds the same
      // content. Byte comparison alone would spam the user's real repository
      // with duplicate mirror commits, because docx re-serialization changes
      // bytes (zip timestamps) while the text stays identical — the same
      // noise the internal store already dedups on text.
      let head: string | null = null
      try {
        head = await git.resolveRef({ fs, gitdir, ref: branch })
      } catch {
        head = null
      }
      if (head) {
        try {
          const headBlob = Buffer.from(
            (await git.readBlob({ fs, gitdir, oid: head, filepath: relPath })).blob,
          )
          if (sameDocumentContent(headBlob, Buffer.from(bytes))) {
            return { ok: true }
          }
        } catch {
          /* head has no such path yet */
        }
      }

      const writtenBlob = await git.writeBlob({ fs, gitdir, blob: bytes })
      const treeOid = await writeNestedTree(fs, gitdir, relPath, writtenBlob)
      const timestamp = Math.floor(Date.now() / 1000)
      const author = {
        name: 'GenOffice',
        email: 'genoffice@localhost',
        timestamp,
        timezoneOffset: 0,
      }
      await git.commit({
        fs,
        gitdir,
        message: `genoffice: ${source}`,
        author,
        committer: author,
        tree: treeOid,
        parent: head ? [head] : undefined,
        ref: `refs/heads/${branch}`,
      })
      return { ok: true }
    } catch (err) {
      return { ok: false, error: err instanceof Error ? err.message : String(err) }
    }
  })
}

/**
 * Write a tree containing a single file at a possibly nested path, building
 * one tree object per directory level. `relPath` uses forward slashes.
 * Returns the oid of the top-level tree.
 */
async function writeNestedTree(
  fs: FsClient,
  gitdir: string,
  relPath: string,
  blobOid: string,
): Promise<string> {
  const parts = relPath.split('/')
  // Build from the deepest level up: the leaf tree holds the file, each
  // parent tree holds the child tree under its directory name.
  let treeOid: string
  let entries: { path: string; mode: string; oid: string; type: 'blob' | 'tree' }[]
  if (parts.length === 1) {
    entries = [{ path: parts[0]!, mode: '100644', oid: blobOid, type: 'blob' }]
    treeOid = await git.writeTree({ fs, gitdir, tree: entries })
    return treeOid
  }
  // deepest first
  entries = [{ path: parts[parts.length - 1]!, mode: '100644', oid: blobOid, type: 'blob' }]
  treeOid = await git.writeTree({ fs, gitdir, tree: entries })
  for (let i = parts.length - 2; i >= 0; i--) {
    entries = [{ path: parts[i]!, mode: '040000', oid: treeOid, type: 'tree' }]
    treeOid = await git.writeTree({ fs, gitdir, tree: entries })
  }
  return treeOid
}
