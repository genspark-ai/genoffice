import { describe, it, expect, beforeAll, afterAll } from 'vitest'
import { assertStoreInvariants } from './helpers.js'
import { mkdtemp, rm, writeFile, readFile, readdir, mkdir } from 'node:fs/promises'
import { execSync } from 'node:child_process'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import {
  ensureRepo,
  repoExists,
  commitVersion,
  listVersions,
  readVersion,
  pruneVersions,
  gcRepo,
  renameVersionBranch,
  repoNameFor,
  branchFor,
  repoDirFor,
  versionCommit,
  status,
  isExternalMirrorEnabled,
  setExternalMirrorEnabled,
  versionExistsInHistory,
  queueVersionCommitMessage,
  clearQueuedVersionCommitMessage,
} from '../src/index.js'

let userData: string
const docPath = join(tmpdir(), 'docs', 'Отчет Q4.docx')

beforeAll(async () => {
  userData = await mkdtemp(join(tmpdir(), 'docver-'))
})

afterAll(async () => {
  await rm(userData, { recursive: true, force: true })
})

describe('naming', () => {
  it('repoNameFor keeps a readable slug plus a path hash', () => {
    const name = repoNameFor('C:\\Users\\x\\Documents\\Отчет Q4.docx')
    expect(name).toMatch(/^отчет-q4-[0-9a-f]{8}\.docx$/)
  })

  it('repoNameFor distinguishes same-name documents in different folders', () => {
    const a = repoNameFor('C:\\a\\report.docx')
    const b = repoNameFor('C:\\b\\report.docx')
    expect(a).not.toBe(b)
  })

  it('branchFor is stable per path', () => {
    expect(branchFor(docPath)).toBe(branchFor(docPath))
    expect(branchFor(docPath)).not.toBe(branchFor(docPath + 'x'))
  })

  it('repoDirFor points inside userData', () => {
    expect(repoDirFor(userData)).toBe(join(userData, 'doc-versions.git'))
  })
})

describe('repository lifecycle', () => {
  it('ensureRepo creates the repository and repoExists confirms it', async () => {
    expect(await repoExists({ userDataDir: userData, docPath })).toBe(false)
    expect(await ensureRepo({ userDataDir: userData, docPath })).toBe(true)
    expect(await repoExists({ userDataDir: userData, docPath })).toBe(true)
  })

  it('ensureRepo is idempotent', async () => {
    expect(await ensureRepo({ userDataDir: userData, docPath })).toBe(true)
    expect(await ensureRepo({ userDataDir: userData, docPath })).toBe(true)
  })
})

describe('commitVersion', () => {
  it('commits bytes and lists them newest first', async () => {
    const opts = { userDataDir: userData, docPath }
    const v1 = await commitVersion({ ...opts, bytes: Buffer.from('version one'), source: 'manual' })
    expect(v1.ok).toBe(true)
    expect(v1.oid).toBeTruthy()

    const v2 = await commitVersion({
      ...opts,
      bytes: Buffer.from('version two'),
      source: 'autosave',
    })
    expect(v2.ok).toBe(true)
    expect(v2.oid).not.toBe(v1.oid)

    const versions = await listVersions(opts)
    expect(versions).toHaveLength(2)
    expect(versions[0]!.oid).toBe(v2.oid)
    expect(versions[0]!.source).toBe('autosave')
    expect(versions[0]!.sizeBytes).toBe('version two'.length)
    expect(versions[1]!.oid).toBe(v1.oid)
    expect(versions[1]!.source).toBe('manual')
  })

  it('labels an explicit panel commit as commit, not manual', async () => {
    const docPath = join(tmpdir(), 'docs', 'source-commit.docx')
    const opts = { userDataDir: userData, docPath }
    const first = await commitVersion({
      ...opts,
      bytes: Buffer.from('saved'),
      source: 'manual',
    })
    const second = await commitVersion({
      ...opts,
      bytes: Buffer.from('committed'),
      source: 'commit',
      message: 'Checkpoint',
    })
    expect(first.ok && second.ok).toBe(true)
    const versions = await listVersions(opts)
    expect(versions[0]!.source).toBe('commit')
    expect(versions[0]!.message).toBe('Checkpoint')
    expect(versions[1]!.source).toBe('manual')
  })

  it('a queued shell message turns the consuming save-hook commit into commit', async () => {
    const docPath = join(tmpdir(), 'docs', 'queued-source.docx')
    const opts = { userDataDir: userData, docPath }
    queueVersionCommitMessage(docPath, 'flush commit')
    // the app's save hook fires without a message: the queued shell message
    // names it AND marks it as the panel's Commit (not the green Save)
    const result = await commitVersion({
      ...opts,
      bytes: Buffer.from('flushed'),
      source: 'manual',
    })
    expect(result.ok).toBe(true)
    const versions = await listVersions(opts)
    expect(versions[0]!.source).toBe('commit')
    expect(versions[0]!.message).toBe('flush commit')
  })

  it('serializes concurrent commits of the SAME document into one linear chain', async () => {
    const concurrentPath = join(tmpdir(), 'docs', 'concurrent-same.docx')
    const opts = { userDataDir: userData, docPath: concurrentPath }
    const results = await Promise.all(
      Array.from({ length: 12 }, (_, i) =>
        commitVersion({
          ...opts,
          bytes: Buffer.from(`concurrent-${i}`),
          source: 'manual',
        }),
      ),
    )
    expect(results.every((r) => r.ok)).toBe(true)
    const versions = await listVersions(opts)
    expect(versions).toHaveLength(12)
    // every commit is reachable and readable (no orphaned ref race)
    const contents = new Set<string>()
    for (const v of versions) {
      const bytes = await readVersion({ ...opts, oid: v.oid })
      expect(bytes).not.toBeNull()
      contents.add(Buffer.from(bytes!).toString())
    }
    expect(contents.size).toBe(12)
    await assertStoreInvariants({ userDataDir: userData, docPath: concurrentPath })
  })

  it('skips a commit when bytes are identical to HEAD', async () => {
    const opts = { userDataDir: userData, docPath }
    const before = await listVersions(opts)
    const result = await commitVersion({
      ...opts,
      bytes: Buffer.from('version two'),
      source: 'autosave',
    })
    expect(result.ok).toBe(true)
    expect(result.skipped).toBe(true)
    const after = await listVersions(opts)
    expect(after).toHaveLength(before.length)
  })

  it('separate documents get separate histories', async () => {
    const otherPath = join(tmpdir(), 'docs', 'Бюджет.xlsx')
    const opts = { userDataDir: userData, docPath: otherPath }
    await commitVersion({ ...opts, bytes: Buffer.from('sheet v1'), source: 'manual' })
    const mine = await listVersions({ userDataDir: userData, docPath })
    const theirs = await listVersions(opts)
    expect(mine.every((v) => v.message !== 'sheet v1')).toBe(true)
    expect(theirs).toHaveLength(1)
  })

  it('skips a re-serialized ZIP with identical entries but different timestamps', async () => {
    const { default: JSZip } = await import('jszip')
    const zipWithDate = async (date: Date): Promise<Buffer> => {
      const z = new JSZip()
      z.file('word/document.xml', '<w:document><w:body>same</w:body></w:document>', { date })
      z.file('word/media/image1.bin', Buffer.from([1, 2, 3, 4]), { date })
      return z.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })
    }
    const dedupPath = join(tmpdir(), 'docs', 'dedup-zip.docx')
    const opts = { userDataDir: userData, docPath: dedupPath }
    const first = await commitVersion({
      ...opts,
      bytes: await zipWithDate(new Date('2026-01-01T00:00:00Z')),
      source: 'manual',
    })
    expect(first.ok).toBe(true)
    expect(first.skipped).toBeUndefined()
    const before = await listVersions(opts)
    const second = await commitVersion({
      ...opts,
      bytes: await zipWithDate(new Date('2026-06-01T00:00:00Z')),
      source: 'manual',
    })
    expect(second.ok).toBe(true)
    expect(second.skipped).toBe(true)
    expect(await listVersions(opts)).toHaveLength(before.length)
  })

  it('commits a formatting/media-only ZIP change with identical visible text', async () => {
    const { default: JSZip } = await import('jszip')
    const zipWithMedia = async (media: Uint8Array): Promise<Buffer> => {
      const z = new JSZip()
      z.file('word/document.xml', '<w:document><w:body>same text</w:body></w:document>')
      z.file('word/styles.xml', '<w:styles><w:style w:styleId="Bold"/></w:styles>')
      z.file('word/media/image1.bin', media)
      return z.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })
    }
    const dedupPath = join(tmpdir(), 'docs', 'media-only.docx')
    const opts = { userDataDir: userData, docPath: dedupPath }
    const first = await commitVersion({
      ...opts,
      bytes: await zipWithMedia(Buffer.from([1, 2, 3, 4])),
      source: 'manual',
    })
    expect(first.ok).toBe(true)
    const before = await listVersions(opts)
    // visible text unchanged, media bytes changed: must be a new version
    const second = await commitVersion({
      ...opts,
      bytes: await zipWithMedia(Buffer.from([9, 8, 7, 6])),
      source: 'manual',
    })
    expect(second.ok).toBe(true)
    expect(second.skipped).toBeUndefined()
    expect(await listVersions(opts)).toHaveLength(before.length + 1)
  })

  it('commits non-ZIP bytes that differ even when only metadata changed', async () => {
    const dedupPath = join(tmpdir(), 'docs', 'annot-only.pdf')
    const opts = { userDataDir: userData, docPath: dedupPath }
    await commitVersion({ ...opts, bytes: Buffer.from('%PDF-1.4 same text'), source: 'manual' })
    const before = await listVersions(opts)
    // PDF annotation/encryption change keeps extracted text identical
    const result = await commitVersion({
      ...opts,
      bytes: Buffer.from('%PDF-1.4 same text\n%%EOF\n%annotation'),
      source: 'manual',
    })
    expect(result.ok).toBe(true)
    expect(result.skipped).toBeUndefined()
    expect(await listVersions(opts)).toHaveLength(before.length + 1)
  })
})

describe('status', () => {
  it('reports no HEAD for an unversioned document', async () => {
    const st = await status({
      userDataDir: userData,
      docPath: join(tmpdir(), 'docs', 'never.docx'),
    })
    expect(st.hasHead).toBe(false)
  })

  it('reports clean right after a commit and dirty after the disk changes', async () => {
    const stPath = join(tmpdir(), 'docs', 'status-check.docx')
    const dir = join(tmpdir(), 'docs')
    await mkdir(dir, { recursive: true })
    await writeFile(stPath, Buffer.from('disk v1'))
    const opts = { userDataDir: userData, docPath: stPath }
    await commitVersion({ ...opts, bytes: Buffer.from('disk v1'), source: 'manual' })
    let st = await status(opts)
    expect(st.hasHead).toBe(true)
    expect(st.changed).toBe(false)
    expect(st.headShortOid).toMatch(/^[0-9a-f]{7}$/)
    await writeFile(stPath, Buffer.from('disk v2'))
    st = await status(opts)
    expect(st.changed).toBe(true)
  })
})

describe('readVersion', () => {
  it('returns exact bytes of a version', async () => {
    const opts = { userDataDir: userData, docPath }
    const versions = await listVersions(opts)
    const oldest = versions[versions.length - 1]!
    const bytes = await readVersion({ ...opts, oid: oldest.oid })
    expect(bytes).not.toBeNull()
    expect(Buffer.from(bytes!).toString()).toBe('version one')
  })

  it('returns null for an unknown oid', async () => {
    const bytes = await readVersion({
      userDataDir: userData,
      docPath,
      oid: '0000000000000000000000000000000000000000',
    })
    expect(bytes).toBeNull()
  })
})

describe('binary documents', () => {
  it('round-trips binary content byte-for-byte', async () => {
    const binPath = join(tmpdir(), 'docs', 'binary.docx')
    const opts = { userDataDir: userData, docPath: binPath }
    // PK zip header + random payload, like a real docx
    const bytes = Buffer.concat([
      Buffer.from('PK\x03\x04'),
      Buffer.from(Array.from({ length: 5000 }, (_, i) => (i * 7919) % 256)),
    ])
    const result = await commitVersion({ ...opts, bytes, source: 'convert' })
    expect(result.ok).toBe(true)
    const read = await readVersion({ ...opts, oid: result.oid! })
    expect(Buffer.from(read!).equals(bytes)).toBe(true)
  })
})

describe('pruneVersions', () => {
  it('keeps the newest versions and drops old ones', async () => {
    const prunePath = join(tmpdir(), 'docs', 'prune.docx')
    const opts = { userDataDir: userData, docPath: prunePath }
    for (let i = 0; i < 10; i++) {
      await commitVersion({ ...opts, bytes: Buffer.from(`v${i}`), source: 'manual' })
    }
    expect(await listVersions(opts)).toHaveLength(10)
    const pruned = await pruneVersions({
      ...opts,
      maxAgeMs: Number.MAX_SAFE_INTEGER,
      maxVersions: 4,
      keepNewest: 3,
      keepOldest: 1,
    })
    // Policy (BH-S fix): keepOldest is an absolute floor — the base (v0)
    // survives even when maxVersions truncates the window: newest-4 + base.
    expect(pruned.removed).toBe(5)
    const remaining = await listVersions(opts)
    expect(remaining).toHaveLength(5)
    expect(remaining[0]!.message.trim()).toBe('manual')
    // newest content still readable
    const newest = await readVersion({ ...opts, oid: remaining[0]!.oid })
    expect(Buffer.from(newest!).toString()).toBe('v9')
    // base still readable
    const base = await readVersion({ ...opts, oid: remaining[remaining.length - 1]!.oid })
    expect(Buffer.from(base!).toString()).toBe('v0')
  })

  it('never prunes below keepOldest', async () => {
    const prunePath = join(tmpdir(), 'docs', 'prune2.docx')
    const opts = { userDataDir: userData, docPath: prunePath }
    for (let i = 0; i < 5; i++) {
      await commitVersion({ ...opts, bytes: Buffer.from(`p${i}`), source: 'manual' })
    }
    const pruned = await pruneVersions({
      ...opts,
      maxAgeMs: 0, // everything is "old"
      maxVersions: 1,
      keepNewest: 2,
      keepOldest: 2,
    })
    const remaining = await listVersions(opts)
    // BH-S fix: newest window (keepNewest floor → 2) PLUS the oldest
    // keepOldest=2 entries outside the window: p4,p3 + p0,p1.
    expect(remaining).toHaveLength(4)
    expect(pruned.removed).toBe(1)
  })

  it('age-based trimming never drops the oldest (base) version', async () => {
    // Regression: the age filter used to cut everything at or past
    // keepNewest when older than maxAgeMs, including the base version,
    // violating the keepOldest floor.
    const prunePath = join(tmpdir(), 'docs', 'prune3.docx')
    const opts = { userDataDir: userData, docPath: prunePath }
    for (let i = 0; i < 6; i++) {
      await commitVersion({ ...opts, bytes: Buffer.from(`a${i}`), source: 'manual' })
    }
    const pruned = await pruneVersions({
      ...opts,
      maxAgeMs: 0, // every commit is older than the cutoff
      maxVersions: 50,
      keepNewest: 2,
      keepOldest: 1,
    })
    const remaining = await listVersions(opts)
    // keepNewest=2 plus the base floor: the oldest version must survive.
    expect(remaining.length).toBeGreaterThanOrEqual(3)
    const oldest = remaining[remaining.length - 1]!
    const oldestBytes = await readVersion({ ...opts, oid: oldest.oid })
    expect(Buffer.from(oldestBytes!).toString()).toBe('a0')
    expect(pruned.removed).toBe(6 - remaining.length)
  })
})

describe('gcRepo', () => {
  it('packs reachable objects without breaking reads', async () => {
    const gcPath = join(tmpdir(), 'docs', 'gc.docx')
    const opts = { userDataDir: userData, docPath: gcPath }
    for (let i = 0; i < 5; i++) {
      await commitVersion({ ...opts, bytes: Buffer.from(`g${i}`.repeat(100)), source: 'manual' })
    }
    // minLooseBytes: 0 forces the gc pass regardless of store size (the test
    // store is tiny; the production timer uses the 8 MB default)
    expect(await gcRepo(userData, { minLooseBytes: 0 })).toBe(true)
    const versions = await listVersions(opts)
    expect(versions).toHaveLength(5)
    // newest first: versions[0] is the last commit (g4), versions[4] the first (g0)
    const newest = await readVersion({ ...opts, oid: versions[0]!.oid })
    expect(Buffer.from(newest!).toString()).toBe('g4'.repeat(100))
    const oldest = await readVersion({ ...opts, oid: versions[versions.length - 1]!.oid })
    expect(Buffer.from(oldest!).toString()).toBe('g0'.repeat(100))
  })

  it('deletes unreachable loose objects left by prune', async () => {
    const isoDir = await mkdtemp(join(tmpdir(), 'docver-gc-orphan-'))
    try {
      const docPath = join(tmpdir(), 'docs', 'gc-orphan.docx')
      const opts = { userDataDir: isoDir, docPath }
      await ensureRepo(opts)
      for (let i = 0; i < 8; i++) {
        await commitVersion({ ...opts, bytes: Buffer.from(`o${i}`.repeat(200)), source: 'manual' })
      }
      // prune drops the oldest versions; their objects become unreachable
      await pruneVersions({
        ...opts,
        maxAgeMs: Number.MAX_SAFE_INTEGER,
        maxVersions: 3,
        keepNewest: 2,
        keepOldest: 1,
      })
      // gc with threshold 0 runs the full pass and deletes the orphans
      expect(await gcRepo(isoDir, { minLooseBytes: 0 })).toBe(true)
      // the surviving window is still fully readable (newest-3 + base floor)
      const versions = await listVersions(opts)
      expect(versions).toHaveLength(4)
      const newest = await readVersion({ ...opts, oid: versions[0]!.oid })
      expect(Buffer.from(newest!).toString()).toBe('o7'.repeat(200))
      // every loose object is packed and deleted; only the pack remains
      const objectsDir = join(repoDirFor(isoDir), 'objects')
      const prefixes = (await readdir(objectsDir)).filter((p) => /^[0-9a-f]{2}$/.test(p))
      let looseCount = 0
      for (const prefix of prefixes) {
        looseCount += (await readdir(join(objectsDir, prefix))).length
      }
      expect(looseCount).toBe(0)
    } finally {
      await rm(isoDir, { recursive: true, force: true })
    }
  })

  it('produces a pack+idx that native git can read', async () => {
    const isoDir = await mkdtemp(join(tmpdir(), 'docver-gc-ext-'))
    try {
      const docPath = join(tmpdir(), 'docs', 'gc-ext.docx')
      const opts = { userDataDir: isoDir, docPath }
      await ensureRepo(opts)
      for (let i = 0; i < 6; i++) {
        await commitVersion({
          ...opts,
          bytes: Buffer.from(`ext${i}`.repeat(300)),
          source: 'manual',
        })
      }
      expect(await gcRepo(isoDir, { minLooseBytes: 0 })).toBe(true)

      const gitdir = repoDirFor(isoDir)
      const branches = execSync(`git --git-dir="${gitdir}" branch --format="%(refname:short)"`, {
        encoding: 'utf8',
      })
      expect(branches).toContain('doc/')
      const branch = branches.trim().split('\n')[0]!
      const log = execSync(`git --git-dir="${gitdir}" log --oneline "${branch}"`, {
        encoding: 'utf8',
      })
      expect(log.split('\n').filter(Boolean)).toHaveLength(6)
      // fsck validates pack/idx integrity
      const fsck = execSync(`git --git-dir="${gitdir}" fsck --connectivity-only 2>&1`, {
        encoding: 'utf8',
      })
      expect(fsck).not.toMatch(/error|missing|corrupt/i)
      const versions = await listVersions(opts)
      expect(versions).toHaveLength(6)
      const newest = await readVersion({ ...opts, oid: versions[0]!.oid })
      expect(Buffer.from(newest!).toString()).toBe('ext5'.repeat(300))
    } finally {
      await rm(isoDir, { recursive: true, force: true })
    }
  })
})

describe('renameVersionBranch', () => {
  it('moves history to the new path and keeps it readable', async () => {
    const isoDir = await mkdtemp(join(tmpdir(), 'docver-rename-'))
    try {
      const oldPath = join(tmpdir(), 'docs', 'rename-old.docx')
      const newPath = join(tmpdir(), 'docs', 'rename-new.docx')
      const opts = { userDataDir: isoDir, docPath: oldPath }
      await ensureRepo(opts)
      await commitVersion({ ...opts, bytes: Buffer.from('before rename'), source: 'manual' })
      await commitVersion({ ...opts, bytes: Buffer.from('after rename'), source: 'manual' })

      const before = await listVersions(opts)
      expect(before).toHaveLength(2)

      const result = await renameVersionBranch({ userDataDir: isoDir, oldPath, newPath })
      expect(result.ok).toBe(true)

      // history is now under the new path (2 original commits + 1 rename commit)
      const after = await listVersions({ userDataDir: isoDir, docPath: newPath })
      expect(after).toHaveLength(3)
      expect(after[0]!.message).toContain('rename')

      // the old path has no history anymore
      const oldVersions = await listVersions({ userDataDir: isoDir, docPath: oldPath })
      expect(oldVersions).toHaveLength(0)

      // content of the newest version is readable under the new path
      const bytes = await readVersion({
        userDataDir: isoDir,
        docPath: newPath,
        oid: after[0]!.oid,
      })
      expect(Buffer.from(bytes!).toString()).toBe('after rename')
    } finally {
      await rm(isoDir, { recursive: true, force: true })
    }
  })

  it('returns ok:false when the old branch does not exist', async () => {
    const result = await renameVersionBranch({
      userDataDir: userData,
      oldPath: join(tmpdir(), 'docs', 'never-existed.docx'),
      newPath: join(tmpdir(), 'docs', 'target.docx'),
    })
    expect(result.ok).toBe(false)
  })

  it('ensureRepo migrates history after an external rename (old path gone)', async () => {
    const isoDir = await mkdtemp(join(tmpdir(), 'docver-extrename-'))
    try {
      // The migration heuristic requires the same basename (a move that
      // keeps the name); extension-only matches are deliberately refused.
      const oldPath = join(tmpdir(), 'docs', 'external.docx')
      const newPath = join(tmpdir(), 'elsewhere', 'external.docx')
      const opts = { userDataDir: isoDir, docPath: oldPath }
      await ensureRepo(opts)
      await commitVersion({
        ...opts,
        bytes: Buffer.from('history before rename'),
        source: 'manual',
      })
      await commitVersion({ ...opts, bytes: Buffer.from('history after rename'), source: 'manual' })

      // the old path no longer exists on disk (simulating external rename)
      // (we never created it on disk, so existsSync is already false)

      // opening the new path triggers ensureRepo → should migrate
      await ensureRepo({ userDataDir: isoDir, docPath: newPath })

      // history is now under the new path
      const versions = await listVersions({ userDataDir: isoDir, docPath: newPath })
      expect(versions.length).toBeGreaterThanOrEqual(2)
      const newest = await readVersion({
        userDataDir: isoDir,
        docPath: newPath,
        oid: versions[0]!.oid,
      })
      expect(Buffer.from(newest!).toString()).toBe('history after rename')

      // Regression: the stale entry must be dropped from the version map,
      // otherwise every subsequent open re-triggers the rename detection.
      const mapRaw = await readFile(join(repoDirFor(isoDir), 'version-map.json'), 'utf8')
      const map = JSON.parse(mapRaw) as Record<string, string>
      expect(map[oldPath]).toBeUndefined()
      expect(map[newPath]).toBe(branchFor(newPath))
    } finally {
      await rm(isoDir, { recursive: true, force: true })
    }
  })

  it('history survives a rollback-to-checkpoint then re-edit cycle', async () => {
    // The user's scenario: close with "save to history" (commit buffer), open
    // the document, roll back to an older checkpoint (restore), edit, save.
    // The store must keep every step reachable and readable.
    const isoDir = await mkdtemp(join(tmpdir(), 'docver-rollback-'))
    try {
      const path = join(tmpdir(), 'docs', 'rollback.docx')
      const opts = { userDataDir: isoDir, docPath: path }
      await ensureRepo(opts)
      await commitVersion({ ...opts, bytes: Buffer.from('v1 original'), source: 'manual' })
      await commitVersion({ ...opts, bytes: Buffer.from('v2 edited'), source: 'manual' })

      // rollback: read an older version's bytes and commit them (what
      // versions:open does — the bytes go back into the document)
      const versions = await listVersions(opts)
      const oldest = versions[versions.length - 1]!
      const rolledBack = await readVersion({ ...opts, oid: oldest.oid })
      expect(rolledBack).not.toBeNull()
      await commitVersion({ ...opts, bytes: Buffer.from(rolledBack!), source: 'restore' })

      // edit on top of the rolled-back content and save
      await commitVersion({
        ...opts,
        bytes: Buffer.from('v3 new edit after rollback'),
        source: 'manual',
      })

      const after = await listVersions(opts)
      expect(after.length).toBe(4)
      const contents = await Promise.all(
        after.map((v) =>
          readVersion({ ...opts, oid: v.oid }).then((b) => Buffer.from(b!).toString()),
        ),
      )
      expect(contents).toContain('v1 original')
      expect(contents).toContain('v2 edited')
      expect(contents).toContain('v3 new edit after rollback')
      // status reports the working tree against the newest commit
      const st = await status(opts)
      expect(st.hasHead).toBe(true)
      expect(st.changed).toBe(false)
    } finally {
      await rm(isoDir, { recursive: true, force: true })
    }
  })
})

describe('history membership and queued commit messages', () => {
  it('versionExistsInHistory accepts only commits of this document branch', async () => {
    const a = join(tmpdir(), 'docs', 'member-a.docx')
    const b = join(tmpdir(), 'docs', 'member-b.docx')
    const ra = await commitVersion({
      userDataDir: userData,
      docPath: a,
      bytes: Buffer.from('a1'),
      source: 'manual',
    })
    const rb = await commitVersion({
      userDataDir: userData,
      docPath: b,
      bytes: Buffer.from('b1'),
      source: 'manual',
    })
    expect(ra.ok && rb.ok).toBe(true)
    expect(await versionExistsInHistory({ userDataDir: userData, docPath: a, oid: ra.oid! })).toBe(
      true,
    )
    // another document's commit must never be restorable/diffable under a
    expect(await versionExistsInHistory({ userDataDir: userData, docPath: a, oid: rb.oid! })).toBe(
      false,
    )
    expect(
      await versionExistsInHistory({ userDataDir: userData, docPath: a, oid: '0'.repeat(40) }),
    ).toBe(false)
  })

  it('a queued message names the next commit; an explicit message wins', async () => {
    const docPath = join(tmpdir(), 'docs', 'queued.docx')
    const opts = { userDataDir: userData, docPath }
    queueVersionCommitMessage(docPath, 'from the shell flush')
    const first = await commitVersion({
      ...opts,
      bytes: Buffer.from('queued v1'),
      source: 'manual',
    })
    expect(first.ok).toBe(true)
    let versions = await listVersions(opts)
    expect(versions[0]!.message).toBe('from the shell flush')

    // explicit message wins and discards a stale queued entry
    queueVersionCommitMessage(docPath, 'stale queued')
    const second = await commitVersion({
      ...opts,
      bytes: Buffer.from('queued v2'),
      source: 'manual',
      message: 'explicit message',
    })
    expect(second.ok).toBe(true)
    versions = await listVersions(opts)
    expect(versions[0]!.message).toBe('explicit message')

    // clearing drops a queued message that is no longer needed
    queueVersionCommitMessage(docPath, 'never used')
    clearQueuedVersionCommitMessage(docPath)
    const third = await commitVersion({
      ...opts,
      bytes: Buffer.from('queued v3'),
      source: 'manual',
    })
    // the cleared queued message must not name this commit
    expect(third.ok).toBe(true)
    versions = await listVersions(opts)
    expect(versions[0]!.message).toBe('manual')
  })

  it('pruneVersions batchDrop reclaims a block at once and keeps the base', async () => {
    const docPath = join(tmpdir(), 'docs', 'batch-prune.docx')
    const opts = { userDataDir: userData, docPath }
    for (let i = 0; i < 56; i++) {
      await commitVersion({ ...opts, bytes: Buffer.from(`b${i}`), source: 'manual' })
    }
    const pruned = await pruneVersions({
      ...opts,
      maxAgeMs: Number.MAX_SAFE_INTEGER,
      maxVersions: 50,
      keepNewest: 20,
      keepOldest: 1,
      batchDrop: 10,
    })
    // 56 → newest-40 + base-1 = 41 survivors (drops 15)
    expect(pruned.removed).toBe(15)
    const remaining = await listVersions(opts)
    expect(remaining).toHaveLength(41)
    const newest = await readVersion({ ...opts, oid: remaining[0]!.oid })
    expect(Buffer.from(newest!).toString()).toBe('b55')
    const oldest = await readVersion({ ...opts, oid: remaining[remaining.length - 1]!.oid })
    expect(Buffer.from(oldest!).toString()).toBe('b0')
  })

  it('versionCommit cadence does not rewrite survivor oids on every save after the cap', async () => {
    const docPath = join(tmpdir(), 'docs', 'stable-oids.docx')
    const opts = { userDataDir: userData, docPath }
    const retention = {
      ...opts,
      maxAgeMs: Number.MAX_SAFE_INTEGER,
      maxVersions: 50,
      keepNewest: 20,
      keepOldest: 1,
      batchDrop: 10,
    }
    // 51 commits → prune reclaims a batch down to 40 + base
    for (let i = 0; i < 51; i++) {
      await commitVersion({ ...opts, bytes: Buffer.from(`s${i}`), source: 'manual' })
      await pruneVersions(retention)
    }
    const afterPrune = await listVersions(opts)
    const newestOid = afterPrune[0]!.oid
    expect(afterPrune.length).toBeLessThanOrEqual(50)
    // next 8 commits stay under the cap: no prune rebuild, so the older
    // surviving commit that used to be newest keeps its exact oid
    for (let i = 51; i < 59; i++) {
      await commitVersion({ ...opts, bytes: Buffer.from(`s${i}`), source: 'manual' })
      await pruneVersions(retention)
    }
    const after = await listVersions(opts)
    expect(after.length).toBeLessThanOrEqual(50)
    expect(after.some((v) => v.oid === newestOid)).toBe(true)
    const oldEntry = after.find((v) => v.oid === newestOid)!
    expect(Buffer.from((await readVersion({ ...opts, oid: oldEntry.oid }))!).toString()).toBe('s50')
  })

  it('status treats a re-serialized ZIP with equal entries as clean', async () => {
    const { default: JSZip } = await import('jszip')
    const zipWithDate = async (date: Date): Promise<Buffer> => {
      const z = new JSZip()
      z.file('word/document.xml', '<w:document>same</w:document>', { date })
      z.file('word/media/image1.bin', Buffer.from([1, 2, 3]), { date })
      return z.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })
    }
    const docPath = join(tmpdir(), 'docs', 'status-zip.docx')
    await mkdir(join(tmpdir(), 'docs'), { recursive: true })
    const first = await zipWithDate(new Date('2026-01-01T00:00:00Z'))
    await writeFile(docPath, first)
    const opts = { userDataDir: userData, docPath }
    await commitVersion({ ...opts, bytes: first, source: 'manual' })
    await writeFile(docPath, await zipWithDate(new Date('2026-08-01T00:00:00Z')))
    expect((await status(opts)).changed).toBe(false)
    // a media change is detected even though the visible text is unchanged
    const z = await JSZip.loadAsync(await zipWithDate(new Date('2026-08-01T00:00:00Z')))
    z.file('word/media/image1.bin', Buffer.from([9, 9, 9]))
    // give the filesystem timestamp a distinct tick from the cached probe
    await new Promise((r) => setTimeout(r, 5))
    await writeFile(docPath, await z.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }))
    expect((await status(opts)).changed).toBe(true)
  })
})

describe('failure policy', () => {
  it('listVersions returns [] for an unversioned document', async () => {
    const versions = await listVersions({
      userDataDir: userData,
      docPath: join(tmpdir(), 'docs', 'never.docx'),
    })
    expect(versions).toEqual([])
  })

  it('commitVersion reports errors instead of throwing on a broken repo', async () => {
    const brokenDir = join(userData, 'broken')
    const result = await commitVersion({
      userDataDir: brokenDir,
      docPath: join(tmpdir(), 'docs', 'x.docx'),
      bytes: Buffer.from('x'),
      source: 'manual',
    })
    // ensureRepo was never run for brokenDir: init fails or commit fails,
    // but the call must never throw.
    expect(typeof result.ok).toBe('boolean')
  })
})

describe('external mirror setting', () => {
  it('defaults to disabled', () => {
    expect(isExternalMirrorEnabled(join(userData, 'no-such-dir'))).toBe(false)
  })

  it('persists and reads back the enabled flag', () => {
    const dir = join(userData, 'setting-test')
    expect(isExternalMirrorEnabled(dir)).toBe(false)
    setExternalMirrorEnabled(dir, true)
    expect(isExternalMirrorEnabled(dir)).toBe(true)
    setExternalMirrorEnabled(dir, false)
    expect(isExternalMirrorEnabled(dir)).toBe(false)
  })

  it('versionCommit skips mirroring while disabled even inside a git repo', async () => {
    const repoRoot = join(tmpdir(), 'mirror-off-repo')
    await rm(repoRoot, { recursive: true, force: true })
    await mkdir(repoRoot, { recursive: true })
    execSync('git init -q', { cwd: repoRoot })
    const docPath = join(repoRoot, 'inside.docx')
    await writeFile(docPath, Buffer.from('doc'))

    const localUserData = join(userData, 'mirror-off-user')
    // disabled by default: no setting file, so mirroring must not run
    expect(isExternalMirrorEnabled(localUserData)).toBe(false)
    versionCommit(localUserData, docPath, Buffer.from('v1'), 'manual')
    await new Promise((r) => setTimeout(r, 300))

    // the external repo must have no genoffice branch
    const branches = execSync('git branch --list "genoffice/*"', {
      cwd: repoRoot,
      encoding: 'utf8',
    }).trim()
    expect(branches).toBe('')
    await rm(repoRoot, { recursive: true, force: true })
  })

  it('versionCommit mirrors once enabled', async () => {
    const repoRoot = join(tmpdir(), 'mirror-on-repo')
    await rm(repoRoot, { recursive: true, force: true })
    await mkdir(repoRoot, { recursive: true })
    execSync('git init -q', { cwd: repoRoot })
    const docPath = join(repoRoot, 'inside2.docx')
    await writeFile(docPath, Buffer.from('doc'))

    const localUserData = join(userData, 'mirror-on-user')
    setExternalMirrorEnabled(localUserData, true)
    expect(isExternalMirrorEnabled(localUserData)).toBe(true)
    versionCommit(localUserData, docPath, Buffer.from('v1'), 'manual')
    await new Promise((r) => setTimeout(r, 500))

    const branches = execSync('git branch --list "genoffice/*"', {
      cwd: repoRoot,
      encoding: 'utf8',
    }).trim()
    expect(branches).not.toBe('')
    // the listed versions expose the mirror badge data (old panel parity)
    const versions = await listVersions({ userDataDir: localUserData, docPath })
    expect(versions.length).toBeGreaterThanOrEqual(1)
    expect(versions[0]!.externalGit?.repoRoot).toBe(repoRoot)
    await rm(repoRoot, { recursive: true, force: true })
  })
})
