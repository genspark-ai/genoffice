/**
 * Robustness / abnormal-situation suite (test plan §3, AB-*) and bug-hunting
 * verdict tests (BH-*, §7). Everything here asserts the best-effort policy:
 * repository damage or hostile inputs must degrade gracefully, never throw,
 * and never corrupt a healthy store.
 */
import { describe, it, expect, beforeAll, afterAll } from 'vitest'
import { mkdtemp, rm, writeFile, mkdir, readFile, readdir } from 'node:fs/promises'
import { execSync } from 'node:child_process'
import { existsSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import {
  ensureRepo,
  commitVersion,
  listVersions,
  readVersion,
  pruneVersions,
  gcRepo,
  renameVersionBranch,
  status,
  repoDirFor,
  branchFor,
  versionCommit,
  VERSION_MAX_COMMIT_BYTES,
  setExternalMirrorEnabled,
  getExternalMirrorInfo,
  findExternalGitRepo,
  isExternalMirrorEnabled,
} from '../src/index.js'
import { assertStoreInvariants } from './helpers.js'

let userData: string

beforeAll(async () => {
  userData = await mkdtemp(join(tmpdir(), 'docver-robust-'))
})

afterAll(async () => {
  await rm(userData, { recursive: true, force: true })
})

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))

describe('AB-01: damaged store degrades to best-effort', () => {
  it('commitVersion on a store with deleted objects does not throw and reports failure', async () => {
    const dir = join(userData, 'ab01')
    const docPath = join(tmpdir(), 'docs', 'ab01.docx')
    await ensureRepo({ userDataDir: dir, docPath })
    await commitVersion({ userDataDir: dir, docPath, bytes: Buffer.from('v1'), source: 'manual' })
    // Destroy the object database underneath the store.
    const objectsDir = join(repoDirFor(dir), 'objects')
    await rm(objectsDir, { recursive: true, force: true })
    await mkdir(objectsDir, { recursive: true })
    const result = await commitVersion({
      userDataDir: dir,
      docPath,
      bytes: Buffer.from('v2'),
      source: 'manual',
    })
    // Best-effort: either it fails cleanly or it rebuilds — it must not throw,
    // and listVersions must not explode.
    expect(typeof result.ok).toBe('boolean')
    expect(Array.isArray(await listVersions({ userDataDir: dir, docPath }))).toBe(true)
    expect(await status({ userDataDir: dir, docPath })).toBeTruthy()
  })

  it('listVersions/status/readVersion return empty/null for a half-deleted repo', async () => {
    const dir = join(userData, 'ab01b')
    const docPath = join(tmpdir(), 'docs', 'ab01b.docx')
    await ensureRepo({ userDataDir: dir, docPath })
    await commitVersion({ userDataDir: dir, docPath, bytes: Buffer.from('x'), source: 'manual' })
    // Remove the refs directory: branches are gone, objects may remain.
    await rm(join(repoDirFor(dir), 'refs'), { recursive: true, force: true })
    expect(await listVersions({ userDataDir: dir, docPath })).toEqual([])
    const st = await status({ userDataDir: dir, docPath })
    expect(st.hasHead).toBe(false)
    expect(await readVersion({ userDataDir: dir, docPath, oid: '0'.repeat(40) })).toBeNull()
  })
})

describe('AB-02: unwritable userData never breaks the caller', () => {
  it('a userData path occupied by a file fails cleanly', async () => {
    // A file where the userData directory should be: mkdir/init/commit all
    // fail, versionCommit is fire-and-forget and must swallow everything.
    const blocker = join(userData, 'ab02-blocker')
    await writeFile(blocker, 'not a directory')
    const docPath = join(tmpdir(), 'docs', 'ab02.docx')
    versionCommit(blocker, docPath, Buffer.from('v'), 'manual')
    await sleep(200)
    // Direct API must also not throw:
    const ok = await ensureRepo({ userDataDir: blocker, docPath })
    expect(ok).toBe(false)
    const result = await commitVersion({
      userDataDir: blocker,
      docPath,
      bytes: Buffer.from('v'),
      source: 'manual',
    })
    expect(result.ok).toBe(false)
  })
})

describe('AB-03: corrupted version-map.json', () => {
  it('garbage map content disables rename detection without crashing', async () => {
    const dir = join(userData, 'ab03')
    const docPath = join(tmpdir(), 'docs', 'ab03.docx')
    await ensureRepo({ userDataDir: dir, docPath })
    await writeFile(join(repoDirFor(dir), 'version-map.json'), '{not json at all')
    // ensureRepo must survive the garbage and re-write a valid map.
    const ok = await ensureRepo({ userDataDir: dir, docPath: join(tmpdir(), 'docs', 'ab03b.docx') })
    expect(ok).toBe(true)
    const raw = await readFile(join(repoDirFor(dir), 'version-map.json'), 'utf8')
    expect(() => JSON.parse(raw)).not.toThrow()
  })

  it('a map with non-string values does not crash gc prune', async () => {
    const dir = join(userData, 'ab03b')
    const docPath = join(tmpdir(), 'docs', 'ab03c.docx')
    await ensureRepo({ userDataDir: dir, docPath })
    await commitVersion({ userDataDir: dir, docPath, bytes: Buffer.from('x'), source: 'manual' })
    await writeFile(
      join(repoDirFor(dir), 'version-map.json'),
      JSON.stringify({ [docPath]: 42, broken: null }),
    )
    expect(await gcRepo(dir, { minLooseBytes: 0 })).toBe(true)
    const raw = await readFile(join(repoDirFor(dir), 'version-map.json'), 'utf8')
    expect(() => JSON.parse(raw)).not.toThrow()
  })
})

describe('AB-04: corrupted mirror setting/records files', () => {
  it('garbage mirror setting reads as disabled; garbage records read as none', async () => {
    const dir = join(userData, 'ab04')
    await mkdir(dir, { recursive: true })
    await writeFile(join(dir, 'external-git-mirror.json'), 'garbage')
    expect(isExternalMirrorEnabled(dir)).toBe(false)
    setExternalMirrorEnabled(dir, true)
    expect(isExternalMirrorEnabled(dir)).toBe(true)
    await writeFile(join(dir, 'external-mirror-records.json'), '[[[')
    // A fresh process would reload from disk; in-process the cache may hold
    // the old map — either way nothing throws and info stays well-formed.
    const info = getExternalMirrorInfo(join(tmpdir(), 'whatever.docx'), dir)
    expect(info === null || typeof info === 'object').toBe(true)
  })
})

describe('AB-07 / BH-E: concurrent opens keep the version map intact', () => {
  it('100 parallel ensureRepo calls for 100 documents keep every map entry', async () => {
    const dir = join(userData, 'ab07')
    const paths = Array.from({ length: 100 }, (_, i) => join(tmpdir(), 'docs', `ab07-${i}.docx`))
    await Promise.all(paths.map((docPath) => ensureRepo({ userDataDir: dir, docPath })))
    const raw = await readFile(join(repoDirFor(dir), 'version-map.json'), 'utf8')
    const map = JSON.parse(raw) as Record<string, string>
    for (const p of paths) {
      expect(map[p], `map entry missing for ${p}`).toBe(branchFor(p))
    }
  })

  it('parallel commits of two documents do not orphan each other', async () => {
    const dir = join(userData, 'ab07b')
    const a = join(tmpdir(), 'docs', 'ab07a.docx')
    const b = join(tmpdir(), 'docs', 'ab07b.docx')
    await ensureRepo({ userDataDir: dir, docPath: a })
    await ensureRepo({ userDataDir: dir, docPath: b })
    await Promise.all(
      Array.from({ length: 20 }, async (_, i) => {
        await commitVersion({
          userDataDir: dir,
          docPath: a,
          bytes: Buffer.from(`a${i}`),
          source: 'manual',
        })
        await commitVersion({
          userDataDir: dir,
          docPath: b,
          bytes: Buffer.from(`b${i}`),
          source: 'manual',
        })
      }),
    )
    const va = await listVersions({ userDataDir: dir, docPath: a })
    const vb = await listVersions({ userDataDir: dir, docPath: b })
    expect(va).toHaveLength(20)
    expect(vb).toHaveLength(20)
    // INV-1: every oid readable under its own document path
    for (const v of va) {
      expect(await readVersion({ userDataDir: dir, docPath: a, oid: v.oid })).not.toBeNull()
    }
    for (const v of vb) {
      expect(await readVersion({ userDataDir: dir, docPath: b, oid: v.oid })).not.toBeNull()
    }
    // histories did not mix: every a-version holds a-prefixed content
    for (const v of va) {
      const bytes = await readVersion({ userDataDir: dir, docPath: a, oid: v.oid })
      expect(Buffer.from(bytes!).toString()).toMatch(/^a\d+$/)
    }
  })
})

describe('AB-13: very long document paths', () => {
  it('handles a path beyond the 260-char MAX_PATH convention', async () => {
    const dir = join(userData, 'ab13')
    const deep = Array.from(
      { length: 12 },
      (_, i) => `segment-${i}-with-a-reasonably-long-name`,
    ).join('/')
    const docPath = join(dir, deep, 'deep.docx')
    // The doc itself does not need to exist for the store side; ensureRepo
    // only writes the map and inits.
    const ok = await ensureRepo({ userDataDir: dir, docPath })
    expect(ok).toBe(true)
    const result = await commitVersion({
      userDataDir: dir,
      docPath,
      bytes: Buffer.from('deep content'),
      source: 'manual',
    })
    expect(result.ok).toBe(true)
    const versions = await listVersions({ userDataDir: dir, docPath })
    expect(versions).toHaveLength(1)
    const bytes = await readVersion({ userDataDir: dir, docPath, oid: versions[0]!.oid })
    expect(Buffer.from(bytes!).toString()).toBe('deep content')
  })
})

describe('AB-14 / BH-F: path casing behaviour (documented, Windows case-insensitive FS)', () => {
  it('records actual behaviour: different casing hashes to different branches', async () => {
    const dir = join(userData, 'ab14')
    const p1 = join(tmpdir(), 'docs', 'Cased.docx')
    const p2 = join(tmpdir(), 'docs', 'cased.docx')
    await ensureRepo({ userDataDir: dir, docPath: p1 })
    await commitVersion({
      userDataDir: dir,
      docPath: p1,
      bytes: Buffer.from('v1'),
      source: 'manual',
    })
    await ensureRepo({ userDataDir: dir, docPath: p2 })
    // On a case-insensitive filesystem these may be the same file; the store
    // treats them as distinct documents (path hash). This test PINS the
    // behaviour so a future change is a conscious decision.
    const v1 = await listVersions({ userDataDir: dir, docPath: p1 })
    const v2 = await listVersions({ userDataDir: dir, docPath: p2 })
    expect(v1).toHaveLength(1)
    expect(v2).toHaveLength(0)
    expect(branchFor(p1)).not.toBe(branchFor(p2))
  })
})

describe('AB-15: UNC and exotic paths do not crash pure functions', () => {
  it('findExternalGitRepo returns null for a UNC path without throwing', () => {
    // \\localhost refuses fast (no SMB name-resolution stall). A genuinely
    // unreachable server (\\no-such-host\...) blocks every existsSync on an
    // SMB timeout — documented limitation: mirroring is opt-in and production
    // UNC documents live on shares that are reachable (the file was just read
    // from one). BH-M in the test plan.
    expect(findExternalGitRepo('\\\\localhost\\nope-share\\dir\\doc.docx')).toBeNull()
  }, 20_000)

  it('repoNameFor/branchFor are total functions for exotic inputs', async () => {
    const { repoNameFor, branchFor: bf } = await import('../src/index.js')
    for (const p of ['', 'x', '.hidden', 'a.b.c.d', '\\\\?\\C:\\very\\long.docx', 'файл-🎉.docx']) {
      expect(typeof repoNameFor(p)).toBe('string')
      expect(repoNameFor(p).length).toBeGreaterThan(0)
      expect(bf(p)).toMatch(/^doc\/[0-9a-f]{16}$/)
    }
  })
})

describe('AB-17: clock moved backwards does not mass-delete history', () => {
  it('prune with future timestamps keeps everything within the window', async () => {
    const dir = join(userData, 'ab17')
    const docPath = join(tmpdir(), 'docs', 'ab17.docx')
    await ensureRepo({ userDataDir: dir, docPath })
    for (let i = 0; i < 6; i++) {
      await commitVersion({
        userDataDir: dir,
        docPath,
        bytes: Buffer.from(`t${i}`),
        source: 'manual',
      })
    }
    // maxAgeMs = 0 means "everything is older than the cutoff" — the age
    // filter must still respect keepNewest and the base floor.
    const pruned = await pruneVersions({
      userDataDir: dir,
      docPath,
      maxAgeMs: 0,
      maxVersions: 50,
      keepNewest: 2,
      keepOldest: 1,
    })
    const remaining = await listVersions({ userDataDir: dir, docPath })
    expect(remaining.length).toBeGreaterThanOrEqual(3)
    expect(pruned.removed).toBe(6 - remaining.length)
    // INV-5: base survives
    const oldest = remaining[remaining.length - 1]!
    const bytes = await readVersion({ userDataDir: dir, docPath, oid: oldest.oid })
    expect(Buffer.from(bytes!).toString()).toBe('t0')
  })
})

describe('AB-20: empty document bytes round-trip', () => {
  it('commits, lists and restores zero-byte content', async () => {
    const dir = join(userData, 'ab20')
    const docPath = join(tmpdir(), 'docs', 'empty.docx')
    await ensureRepo({ userDataDir: dir, docPath })
    const result = await commitVersion({
      userDataDir: dir,
      docPath,
      bytes: new Uint8Array(0),
      source: 'manual',
    })
    expect(result.ok).toBe(true)
    const bytes = await readVersion({ userDataDir: dir, docPath, oid: result.oid! })
    expect(bytes).not.toBeNull()
    expect(bytes!.byteLength).toBe(0)
  })
})

describe('BH-A: mirror records must not leak across userDataDirs', () => {
  it('a record written for profile A is invisible to profile B', async () => {
    const repoRoot = join(userData, 'bha-repo')
    await mkdir(repoRoot, { recursive: true })
    execSync('git init -q', { cwd: repoRoot })
    const docPath = join(repoRoot, 'bha.docx')
    await writeFile(docPath, Buffer.from('doc'))

    const dirA = join(userData, 'bha-a')
    const dirB = join(userData, 'bha-b')
    setExternalMirrorEnabled(dirA, true)
    expect(isExternalMirrorEnabled(dirB)).toBe(false)

    versionCommit(dirA, docPath, Buffer.from('v1'), 'manual')
    await sleep(500)

    // Profile A mirrored: the record exists (persisted to disk).
    const infoA = getExternalMirrorInfo(docPath, dirA)
    expect(infoA).not.toBeNull()
    // Profile B never mirrored anything — it must NOT see A's record.
    // (A single global in-memory cache would return A's entry here.)
    expect(getExternalMirrorInfo(docPath, dirB)).toBeNull()
    // And the persisted files are per-profile.
    expect(existsSync(join(dirA, 'external-mirror-records.json'))).toBe(true)
    expect(existsSync(join(dirB, 'external-mirror-records.json'))).toBe(false)
    await rm(repoRoot, { recursive: true, force: true })
  })
})

describe('BH-O: repeated gc must not accumulate pack files', () => {
  it('keeps the pack count bounded across 3 gc passes with new commits between', async () => {
    const dir = join(userData, 'bho')
    const docPath = join(tmpdir(), 'docs', 'bho.docx')
    const mod = await import('../src/index.js')
    await mod.ensureRepo({ userDataDir: dir, docPath })
    const packDir = join(repoDirFor(dir), 'objects', 'pack')
    const countPacks = async (): Promise<number> => {
      try {
        const names = await readdir(packDir)
        return names.filter((n) => n.endsWith('.pack')).length
      } catch {
        return 0
      }
    }
    for (let round = 0; round < 3; round++) {
      for (let i = 0; i < 5; i++) {
        await mod.commitVersion({
          userDataDir: dir,
          docPath,
          bytes: Buffer.from(`round-${round}-${i}`.repeat(100)),
          source: 'manual',
        })
      }
      // minLooseBytes: 0 forces the full pack pass every round
      expect(await mod.gcRepo(dir, { minLooseBytes: 0 })).toBe(true)
    }
    const packs = await countPacks()
    // Each gc writes a fresh pack covering ALL reachable objects; the previous
    // pack is then fully redundant. Accumulation would grow the store without
    // bound (hourly timer × session length). Expect exactly one pack.
    expect(packs).toBe(1)
    // And history is still intact after the pack churn.
    const versions = await mod.listVersions({ userDataDir: dir, docPath })
    expect(versions).toHaveLength(15)
    await assertStoreInvariants({ userDataDir: dir, docPath })
  })
})

describe('INV-13: mirror touches only its own genoffice/* ref', () => {
  it('every other ref, the working tree and HEAD survive a mirror cycle byte-identical', async () => {
    const repoRoot = join(userData, 'inv13-repo')
    await mkdir(repoRoot, { recursive: true })
    execSync('git init -b main -q', { cwd: repoRoot })
    execSync('git config user.email t@t && git config user.name t', { cwd: repoRoot })
    await writeFile(join(repoRoot, 'README.md'), '# test\n')
    execSync('git add -A && git commit -qm init', { cwd: repoRoot })
    // a side branch so "other refs" is a real set
    execSync('git branch feature-x', { cwd: repoRoot })

    const refsBefore = execSync('git for-each-ref --format="%(refname) %(objectname)"', {
      cwd: repoRoot,
      encoding: 'utf8',
    })
    const headBefore = execSync('git rev-parse HEAD', { cwd: repoRoot, encoding: 'utf8' })

    const { mirrorToExternalGit } = await import('../src/index.js')
    const docPath = join(repoRoot, 'nested', 'dir', 'inv13.docx')
    const result = await mirrorToExternalGit(docPath, Buffer.from('mirror me'), 'manual')
    expect(result.ok).toBe(true)

    const refsAfter = execSync('git for-each-ref --format="%(refname) %(objectname)"', {
      cwd: repoRoot,
      encoding: 'utf8',
    })
    // every pre-existing ref is unchanged; only genoffice/* refs were added
    for (const line of refsBefore.trim().split('\n')) {
      expect(refsAfter, `ref changed: ${line}`).toContain(line)
    }
    const added = refsAfter
      .trim()
      .split('\n')
      .filter((r) => !refsBefore.includes(r))
    expect(added.length).toBeGreaterThan(0)
    for (const r of added) {
      expect(r, `unexpected ref mutated: ${r}`).toMatch(/^refs\/heads\/genoffice\//)
    }
    // HEAD and the working tree are untouched
    expect(execSync('git rev-parse HEAD', { cwd: repoRoot, encoding: 'utf8' })).toBe(headBefore)
    const status = execSync('git status --porcelain', { cwd: repoRoot, encoding: 'utf8' }).trim()
    expect(status).toBe('')
    await rm(repoRoot, { recursive: true, force: true })
  })
})

describe('encrypted-skip contract (all seven apps rely on it)', () => {
  it('versionCommit with isEncrypted()=true writes no version at all', async () => {
    const dir = join(userData, 'enc-contract')
    const docPath = join(tmpdir(), 'docs', 'enc-contract.docx')
    versionCommit(dir, docPath, Buffer.from('ciphertext-ish'), 'manual', () => true)
    await sleep(400)
    // nothing committed, no repo side effects visible through the API
    expect(await listVersions({ userDataDir: dir, docPath })).toEqual([])
    expect((await status({ userDataDir: dir, docPath })).hasHead).toBe(false)
  })
})

describe('size-cap contract (stability on huge binaries)', () => {
  it('versionCommit skips commits above VERSION_MAX_COMMIT_BYTES instead of spiking memory', async () => {
    const dir = join(userData, 'cap-contract')
    const docPath = join(tmpdir(), 'docs', 'cap-contract.xlsx')
    // allocUnsafe: no zero-fill, so the 512 MB+ probe stays cheap in virtual
    // memory — the point of the cap is to keep the main process from holding
    // a giant buffer for a best-effort commit (sheets/slides read the whole
    // file back from disk before committing)
    const huge = Buffer.allocUnsafe(VERSION_MAX_COMMIT_BYTES + 1)
    versionCommit(dir, docPath, huge, 'manual')
    await sleep(400)
    expect(await listVersions({ userDataDir: dir, docPath })).toEqual([])
    expect((await status({ userDataDir: dir, docPath })).hasHead).toBe(false)
    // bytes below the cap commit normally
    versionCommit(dir, docPath, Buffer.from('small'), 'manual')
    await sleep(400)
    expect(await listVersions({ userDataDir: dir, docPath })).toHaveLength(1)
  })
})

describe('BH-J: status() cache invalidation', () => {
  it('invalidates on HEAD change and on disk change (incl. same-size writes)', async () => {
    const dir = join(userData, 'bhj')
    const docPath = join(tmpdir(), 'docs', 'bhj.docx')
    const mod = await import('../src/index.js')
    await mod.ensureRepo({ userDataDir: dir, docPath })
    await writeFile(docPath, Buffer.from('disk v1'))
    await mod.commitVersion({
      userDataDir: dir,
      docPath,
      bytes: Buffer.from('disk v1'),
      source: 'manual',
    })

    // clean, then a cached repeat with the identical result
    let st = await mod.status({ userDataDir: dir, docPath })
    expect(st.changed).toBe(false)
    const first = st
    st = await mod.status({ userDataDir: dir, docPath })
    expect(st).toEqual(first)

    // disk changed (different size) → cache must miss, dirty
    await writeFile(docPath, Buffer.from('disk v22'))
    st = await mod.status({ userDataDir: dir, docPath })
    expect(st.changed).toBe(true)

    // HEAD moved (commit) → invalidation by headOid, clean again
    await mod.commitVersion({
      userDataDir: dir,
      docPath,
      bytes: Buffer.from('disk v22'),
      source: 'manual',
    })
    st = await mod.status({ userDataDir: dir, docPath })
    expect(st.changed).toBe(false)
    expect(st.headOid).toBeTruthy()

    // same-size disk change (mtime moves) → invalidation by mtimeMs, dirty
    await new Promise((r) => setTimeout(r, 5))
    await writeFile(docPath, Buffer.from('disk v2x'))
    st = await mod.status({ userDataDir: dir, docPath })
    expect(st.changed).toBe(true)
    expect(st.headOid).toBeTruthy()
  })

  it('a missing file reports unchanged and does not poison the cache', async () => {
    const dir = join(userData, 'bhj2')
    const docPath = join(tmpdir(), 'docs', 'bhj2-missing.docx')
    // The test's own second phase writes this path — remove it first so a
    // previous run cannot leave the file behind (tmpdir outlives the suite).
    await rm(docPath, { force: true })
    const mod = await import('../src/index.js')
    await mod.ensureRepo({ userDataDir: dir, docPath })
    await mod.commitVersion({
      userDataDir: dir,
      docPath,
      bytes: Buffer.from('x'),
      source: 'manual',
    })
    // file does not exist on disk
    const st = await mod.status({ userDataDir: dir, docPath })
    expect(st.hasHead).toBe(true)
    expect(st.changed).toBe(false)
    // recreate it with different content → dirty (no stale cached result)
    await writeFile(docPath, Buffer.from('different'))
    const st2 = await mod.status({ userDataDir: dir, docPath })
    expect(st2.changed).toBe(true)
  })
})

describe('BH-B: deleted document — branch persistence verdict', () => {
  it('pins current behaviour: the branch of a deleted document stays in the store', async () => {
    const dir = join(userData, 'bhb')
    const docPath = join(tmpdir(), 'docs', 'deleted-doc.docx')
    await writeFile(docPath, Buffer.from('content'))
    await ensureRepo({ userDataDir: dir, docPath })
    await commitVersion({
      userDataDir: dir,
      docPath,
      bytes: Buffer.from('content'),
      source: 'manual',
    })
    await rm(docPath, { force: true })
    // gc keeps the branch (history of a deleted file is retained — recovery
    // from accidental deletion). Pins the behaviour; a tombstone policy would
    // change this test deliberately.
    expect(await gcRepo(dir, { minLooseBytes: 0 })).toBe(true)
    const versions = await listVersions({ userDataDir: dir, docPath })
    expect(versions.length).toBeGreaterThanOrEqual(1)
  })
})

describe('BH-I: rename commit source parsing', () => {
  it('pins current behaviour: a rename commit parses as manual (no trailer)', async () => {
    const dir = join(userData, 'bhi')
    const oldPath = join(tmpdir(), 'docs', 'bhi-old.docx')
    const newPath = join(tmpdir(), 'docs', 'bhi-new.docx')
    await ensureRepo({ userDataDir: dir, docPath: oldPath })
    await commitVersion({
      userDataDir: dir,
      docPath: oldPath,
      bytes: Buffer.from('h'),
      source: 'manual',
    })
    const renamed = await renameVersionBranch({ userDataDir: dir, oldPath, newPath })
    expect(renamed.ok).toBe(true)
    const versions = await listVersions({ userDataDir: dir, docPath: newPath })
    const renameCommit = versions[0]!
    expect(renameCommit.message).toContain('rename')
    // No [genversion:] trailer on the rename commit → legacy keyword fallback.
    // 'rename: ...' contains none of the known sources → defaults to manual.
    expect(renameCommit.source).toBe('manual')
  })
})
