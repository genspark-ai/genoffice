/**
 * Long multi-step lifecycle chains with simulated application restarts
 * (test plan §1.2, ML-*). A "restart" = vi.resetModules() + fresh dynamic
 * import: module-level caches (repo locks, mirror records, repo cache) are
 * dropped exactly like a new process, while everything on disk (repository,
 * version-map, mirror setting/records) persists.
 */
import { describe, it, expect, beforeAll, afterAll, vi } from 'vitest'
import { mkdtemp, rm, writeFile, mkdir } from 'node:fs/promises'
import { execSync } from 'node:child_process'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { assertStoreInvariants, assertMapConsistency, assertNativeGitReadable } from './helpers.js'

let userData: string

beforeAll(async () => {
  userData = await mkdtemp(join(tmpdir(), 'docver-lifecycle-'))
})

afterAll(async () => {
  await rm(userData, { recursive: true, force: true })
})

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))

/** Simulate an application restart: fresh module state, same disk. */
async function restart(): Promise<typeof import('../src/index.js')> {
  vi.resetModules()
  return await import('../src/index.js')
}

describe('ML-01: edit → save → restart → reopen keeps history', () => {
  it('survives a full module reload with HEAD intact', async () => {
    const dir = join(userData, 'ml01')
    const docPath = join(tmpdir(), 'docs', 'ml01.docx')
    let mod = await restart()
    await mod.ensureRepo({ userDataDir: dir, docPath })
    await mod.commitVersion({ userDataDir: dir, docPath, bytes: Buffer.from('v1'), source: 'base' })
    await mod.commitVersion({
      userDataDir: dir,
      docPath,
      bytes: Buffer.from('v2'),
      source: 'manual',
    })

    // --- restart ---
    mod = await restart()
    const versions = await mod.listVersions({ userDataDir: dir, docPath })
    expect(versions).toHaveLength(2)
    expect(versions[0]!.message).toBe('manual')
    expect(versions[1]!.message).toBe('base')
    const st = await mod.status({ userDataDir: dir, docPath })
    expect(st.hasHead).toBe(true)
    expect(st.changed).toBe(false)
    await assertStoreInvariants({ userDataDir: dir, docPath })
  })
})

describe('ML-03: restore chain stays fully reachable', () => {
  it('v1 → v2 → restore v1 → v3: all four versions readable, order sane', async () => {
    const dir = join(userData, 'ml03')
    const docPath = join(tmpdir(), 'docs', 'ml03.docx')
    const mod = await restart()
    await mod.ensureRepo({ userDataDir: dir, docPath })
    await mod.commitVersion({
      userDataDir: dir,
      docPath,
      bytes: Buffer.from('v1 original'),
      source: 'manual',
    })
    await mod.commitVersion({
      userDataDir: dir,
      docPath,
      bytes: Buffer.from('v2 edited'),
      source: 'manual',
    })

    // restore: read the old version and commit its bytes back (what
    // versions:open + next save do)
    const versions = await mod.listVersions({ userDataDir: dir, docPath })
    const oldest = versions[versions.length - 1]!
    const rolledBack = await mod.readVersion({ userDataDir: dir, docPath, oid: oldest.oid })
    await mod.commitVersion({
      userDataDir: dir,
      docPath,
      bytes: Buffer.from(rolledBack!),
      source: 'restore',
      message: 'before restore check',
    })
    await mod.commitVersion({
      userDataDir: dir,
      docPath,
      bytes: Buffer.from('v3 after rollback'),
      source: 'manual',
    })

    const after = await mod.listVersions({ userDataDir: dir, docPath })
    expect(after).toHaveLength(4)
    const contents = await Promise.all(
      after.map((v) =>
        mod
          .readVersion({ userDataDir: dir, docPath, oid: v.oid })
          .then((b) => Buffer.from(b!).toString()),
      ),
    )
    expect(contents).toContain('v1 original')
    expect(contents).toContain('v2 edited')
    expect(contents).toContain('v3 after rollback')
    await assertStoreInvariants({ userDataDir: dir, docPath })
  })
})

describe('ML-04: 60 saves — retention caps the store, base survives', () => {
  it('keeps ≤50 versions with the base readable after every 10th save', async () => {
    const dir = join(userData, 'ml04')
    const docPath = join(tmpdir(), 'docs', 'ml04.docx')
    const mod = await restart()
    await mod.ensureRepo({ userDataDir: dir, docPath })
    // Production cadence: versionCommit prunes after EVERY commit — mimic it
    // explicitly (commitVersion itself does not prune).
    const retention = {
      maxAgeMs: 30 * 24 * 60 * 60 * 1000,
      maxVersions: 50,
      keepNewest: 20,
      keepOldest: 1,
    }
    for (let i = 0; i < 60; i++) {
      await mod.commitVersion({
        userDataDir: dir,
        docPath,
        bytes: Buffer.from(`save-${i}`),
        source: i % 3 === 0 ? 'autosave' : 'manual',
      })
      await mod.pruneVersions({ userDataDir: dir, docPath, ...retention })
      if ((i + 1) % 10 === 0) {
        const versions = await mod.listVersions({ userDataDir: dir, docPath })
        // BH-S policy: the rolling window (≤50) PLUS the base floor outside
        // it — total ≤ maxVersions + keepOldest.
        expect(versions.length).toBeLessThanOrEqual(51)
        await assertStoreInvariants({ userDataDir: dir, docPath, maxVersions: 51 })
      }
    }
    const final = await mod.listVersions({ userDataDir: dir, docPath })
    expect(final.length).toBeLessThanOrEqual(51)
    // newest is save-59
    expect(final[0]!.message).toBe('manual')
    const newestBytes = await mod.readVersion({ userDataDir: dir, docPath, oid: final[0]!.oid })
    expect(Buffer.from(newestBytes!).toString()).toBe('save-59')
    // base (save-0) survived the retention window
    const oldestBytes = await mod.readVersion({
      userDataDir: dir,
      docPath,
      oid: final[final.length - 1]!.oid,
    })
    expect(Buffer.from(oldestBytes!).toString()).toBe('save-0')
  })
})

describe('ML-05: gc interleaved with a save chain', () => {
  it('history stays readable after gc every 10th save; native git agrees', async () => {
    const dir = join(userData, 'ml05')
    const docPath = join(tmpdir(), 'docs', 'ml05.docx')
    const mod = await restart()
    await mod.ensureRepo({ userDataDir: dir, docPath })
    for (let i = 0; i < 40; i++) {
      await mod.commitVersion({
        userDataDir: dir,
        docPath,
        bytes: Buffer.from(`payload-${i}`.repeat(50)),
        source: 'manual',
      })
      if ((i + 1) % 10 === 0) {
        // minLooseBytes: 0 forces the full pack+orphan-removal pass
        expect(await mod.gcRepo(dir, { minLooseBytes: 0 })).toBe(true)
        const versions = await mod.listVersions({ userDataDir: dir, docPath })
        expect(versions.length).toBeGreaterThan(0)
        await assertStoreInvariants({ userDataDir: dir, docPath })
        // newest content survived the pack
        const newest = await mod.readVersion({ userDataDir: dir, docPath, oid: versions[0]!.oid })
        expect(Buffer.from(newest!).toString()).toBe(`payload-${i}`.repeat(50))
      }
    }
    const final = await mod.listVersions({ userDataDir: dir, docPath })
    await assertNativeGitReadable(dir, docPath, final.length)
  })
})

describe('ML-06: rename → restart → open', () => {
  it('history follows the file across a restart', async () => {
    const dir = join(userData, 'ml06')
    const oldPath = join(tmpdir(), 'docs', 'ml06-old.docx')
    const newPath = join(tmpdir(), 'docs', 'ml06-new.docx')
    let mod = await restart()
    await mod.ensureRepo({ userDataDir: dir, docPath: oldPath })
    await mod.commitVersion({
      userDataDir: dir,
      docPath: oldPath,
      bytes: Buffer.from('h1'),
      source: 'manual',
    })
    await mod.commitVersion({
      userDataDir: dir,
      docPath: oldPath,
      bytes: Buffer.from('h2'),
      source: 'manual',
    })
    const renamed = await mod.renameVersionBranch({ userDataDir: dir, oldPath, newPath })
    expect(renamed.ok).toBe(true)

    // --- restart ---
    mod = await restart()
    const versions = await mod.listVersions({ userDataDir: dir, docPath: newPath })
    expect(versions.length).toBeGreaterThanOrEqual(3) // 2 + rename commit
    expect(await mod.listVersions({ userDataDir: dir, docPath: oldPath })).toHaveLength(0)
    await assertStoreInvariants({ userDataDir: dir, docPath: newPath })
    // INV-4: map consistency after the migration
    await assertMapConsistency(dir)
  })
})

describe('ML-07/08: mirror setting and records persist across restarts', () => {
  it('opt-in flag and mirror records survive a module reload', async () => {
    const repoRoot = join(userData, 'ml07-repo')
    await mkdir(repoRoot, { recursive: true })
    execSync('git init -q', { cwd: repoRoot })
    const docPath = join(repoRoot, 'ml07.docx')
    await writeFile(docPath, Buffer.from('doc'))

    const dir = join(userData, 'ml07-profile')
    let mod = await restart()
    expect(mod.isExternalMirrorEnabled(dir)).toBe(false)
    mod.setExternalMirrorEnabled(dir, true)

    // --- restart: the setting must still be on ---
    mod = await restart()
    expect(mod.isExternalMirrorEnabled(dir)).toBe(true)

    // mirror a version
    mod.versionCommit(dir, docPath, Buffer.from('v1'), 'manual')
    await sleep(600)
    const infoBefore = mod.getExternalMirrorInfo(docPath, dir)
    expect(infoBefore).not.toBeNull()

    // --- restart: the badge record must survive (persisted to disk) ---
    mod = await restart()
    expect(mod.isExternalMirrorEnabled(dir)).toBe(true)
    const infoAfter = mod.getExternalMirrorInfo(docPath, dir)
    expect(infoAfter).not.toBeNull()
    expect(infoAfter!.repoRoot).toBe(infoBefore!.repoRoot)
    expect(infoAfter!.branch).toBe(infoBefore!.branch)

    // the mirror branch really exists in the user's repo
    const branches = execSync('git branch --list "genoffice/*"', {
      cwd: repoRoot,
      encoding: 'utf8',
    })
    expect(branches.trim()).not.toBe('')
    await rm(repoRoot, { recursive: true, force: true })
  })
})

describe('ML-11: 100 no-change autosave ticks do not pile up versions', () => {
  it('text dedup keeps the history at one version', async () => {
    const dir = join(userData, 'ml11')
    const docPath = join(tmpdir(), 'docs', 'ml11.docx')
    const mod = await restart()
    await mod.ensureRepo({ userDataDir: dir, docPath })
    const { default: JSZip } = await import('jszip')
    const serialized = async (tick: number): Promise<Buffer> => {
      const z = new JSZip()
      z.file('word/document.xml', '<w:document>stable content</w:document>', {
        date: new Date(1_700_000_000_000 + tick * 1000),
      })
      return z.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })
    }
    await mod.commitVersion({
      userDataDir: dir,
      docPath,
      bytes: await serialized(0),
      source: 'manual',
    })
    // 100 autosave ticks with re-serialized (different bytes, same content)
    // OOXML packages - the docx zip-timestamp case.
    for (let i = 1; i <= 100; i++) {
      await mod.commitVersion({
        userDataDir: dir,
        docPath,
        bytes: await serialized(i),
        source: 'autosave',
      })
    }
    const versions = await mod.listVersions({ userDataDir: dir, docPath })
    expect(versions).toHaveLength(1)
    await assertStoreInvariants({ userDataDir: dir, docPath })
  })
})

describe('ML-12: status clean/dirty transitions across a restart', () => {
  it('reports clean after commit, dirty after a disk change, still across reload', async () => {
    const dir = join(userData, 'ml12')
    const docPath = join(tmpdir(), 'docs', 'ml12.docx')
    await mkdir(join(tmpdir(), 'docs'), { recursive: true })
    let mod = await restart()
    await mod.ensureRepo({ userDataDir: dir, docPath })
    await writeFile(docPath, Buffer.from('disk v1'))
    await mod.commitVersion({
      userDataDir: dir,
      docPath,
      bytes: Buffer.from('disk v1'),
      source: 'manual',
    })
    expect((await mod.status({ userDataDir: dir, docPath })).changed).toBe(false)

    await writeFile(docPath, Buffer.from('disk v2'))
    expect((await mod.status({ userDataDir: dir, docPath })).changed).toBe(true)

    // --- restart ---
    mod = await restart()
    expect((await mod.status({ userDataDir: dir, docPath })).changed).toBe(true)
    await mod.commitVersion({
      userDataDir: dir,
      docPath,
      bytes: Buffer.from('disk v2'),
      source: 'manual',
    })
    expect((await mod.status({ userDataDir: dir, docPath })).changed).toBe(false)
  })
})
