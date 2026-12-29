/**
 * deleteVersion (design: docs/versions-delete-design.md, 2026-12-25):
 * real deletion via an atomic chain rebuild; base-floor protection; the oid
 * stability contract (versions older than the deletion point keep their oids,
 * newer ones move); the external mirror is untouched by design.
 */
import { describe, it, expect, beforeAll, afterAll, vi } from 'vitest'
import { assertStoreInvariants } from './helpers.js'
import { mkdtemp, rm, writeFile } from 'node:fs/promises'
import { execSync } from 'node:child_process'
import { tmpdir } from 'node:os'
import { join } from 'node:path'

// Failure-injection control (same pattern as prune-atomicity.test.ts): the
// mocked writeCommit counts real calls and throws once the budget is exceeded.
const ctrl = vi.hoisted(() => ({ failAfter: Number.POSITIVE_INFINITY, calls: 0 }))

vi.mock('isomorphic-git', async (importOriginal) => {
  const actual = await importOriginal<typeof import('isomorphic-git')>()
  return {
    ...actual,
    writeCommit: async (...args: Parameters<typeof actual.writeCommit>) => {
      ctrl.calls++
      if (ctrl.calls > ctrl.failAfter) throw new Error('simulated crash mid-delete')
      return actual.writeCommit(...args)
    },
  }
})

import * as git from 'isomorphic-git'
import {
  ensureRepo,
  commitVersion,
  listVersions,
  deleteVersion,
  repoDirFor,
  branchFor,
  nodeFsClient,
  mirrorToExternalGit,
  externalMirrorBranch,
  invalidateExternalGitCache,
} from '../src/index.js'

let userData: string

beforeAll(async () => {
  userData = await mkdtemp(join(tmpdir(), 'docver-delete-'))
})

afterAll(async () => {
  invalidateExternalGitCache()
  await rm(userData, { recursive: true, force: true })
})

/** Seed a fresh document with n versions (v0 = base) and list them newest first. */
async function seed(n: number, docPath: string) {
  const opts = { userDataDir: userData, docPath }
  await ensureRepo(opts)
  for (let i = 0; i < n; i++) {
    const res = await commitVersion({
      ...opts,
      bytes: Buffer.from(`version-${i}`),
      source: 'manual',
      message: `msg-${i}`,
    })
    if (!res.ok) throw new Error(`seed commit failed: ${res.error}`)
  }
  return listVersions(opts)
}

describe('deleteVersion', () => {
  it('deletes a middle version: base oid stable, newer oids move', async () => {
    const docPath = join(tmpdir(), 'docs', 'delete-mid.docx')
    const before = await seed(4, docPath)
    expect(before).toHaveLength(4)
    const [v3, v2, v1, v0] = before
    const res = await deleteVersion({ userDataDir: userData, docPath, oid: v1.oid })
    expect(res.ok).toBe(true)
    const after = await listVersions({ userDataDir: userData, docPath })
    expect(after).toHaveLength(3)
    expect(after.map((v) => v.message)).toEqual(['msg-3', 'msg-2', 'msg-0'])
    expect(after.some((v) => v.oid === v1.oid)).toBe(false)
    // the base keeps its oid: its rebuild is byte-identical (same tree,
    // message, author and committer timestamps, no parent)
    expect(after[2]!.oid).toBe(v0.oid)
    // versions newer than the deletion point moved: their parent changed
    expect(after[0]!.oid).not.toBe(v3.oid)
    expect(after[1]!.oid).not.toBe(v2.oid)
    expect(res.newHeadOid).toBe(after[0]!.oid)
    await assertStoreInvariants({ userDataDir: userData, docPath })
  })

  it('refuses to delete the base (oldest) version', async () => {
    const docPath = join(tmpdir(), 'docs', 'delete-base.docx')
    const before = await seed(3, docPath)
    const base = before[before.length - 1]!
    const res = await deleteVersion({ userDataDir: userData, docPath, oid: base.oid })
    expect(res.ok).toBe(false)
    expect(res.reason).toBe('base-protected')
    expect(await listVersions({ userDataDir: userData, docPath })).toHaveLength(3)
  })

  it('deleting the newest version leaves the previous head oid unchanged', async () => {
    const docPath = join(tmpdir(), 'docs', 'delete-newest.docx')
    const before = await seed(3, docPath)
    const [newest, second] = before
    const res = await deleteVersion({ userDataDir: userData, docPath, oid: newest.oid })
    expect(res.ok).toBe(true)
    const after = await listVersions({ userDataDir: userData, docPath })
    expect(after).toHaveLength(2)
    // the surviving prefix rebuilds byte-identically: same oids
    expect(after[0]!.oid).toBe(second.oid)
    expect(res.newHeadOid).toBe(second.oid)
    await assertStoreInvariants({ userDataDir: userData, docPath })
  })

  it('a single-version document cannot be deleted (it is the base)', async () => {
    const docPath = join(tmpdir(), 'docs', 'delete-lone.docx')
    const [lone] = await seed(1, docPath)
    const res = await deleteVersion({ userDataDir: userData, docPath, oid: lone!.oid })
    expect(res).toMatchObject({ ok: false, reason: 'base-protected' })
  })

  it('reports not-found for an unknown oid and no-branch for an unversioned document', async () => {
    const docPath = join(tmpdir(), 'docs', 'delete-nf.docx')
    const list = await seed(2, docPath)
    const res = await deleteVersion({
      userDataDir: userData,
      docPath,
      oid: 'a'.repeat(40),
    })
    expect(res).toMatchObject({ ok: false, reason: 'not-found' })
    const ghost = join(tmpdir(), 'docs', 'never-versioned.docx')
    const res2 = await deleteVersion({
      userDataDir: userData,
      docPath: ghost,
      oid: list[0]!.oid,
    })
    expect(res2).toMatchObject({ ok: false, reason: 'no-branch' })
  })

  it('keeps the old branch intact when the rebuild crashes mid-chain', async () => {
    const docPath = join(tmpdir(), 'docs', 'delete-crash.docx')
    const before = await seed(5, docPath)
    const fs = nodeFsClient()
    const gitdir = repoDirFor(userData)
    const refBefore = await git.resolveRef({ fs, gitdir, ref: branchFor(docPath) })
    // 4 survivors need 4 writeCommit calls; crash after 2 succeeds
    ctrl.calls = 0
    ctrl.failAfter = 2
    let res
    try {
      res = await deleteVersion({ userDataDir: userData, docPath, oid: before[2]!.oid })
    } finally {
      ctrl.failAfter = Number.POSITIVE_INFINITY
      ctrl.calls = 0
    }
    expect(res.ok).toBe(false)
    const refAfter = await git.resolveRef({ fs, gitdir, ref: branchFor(docPath) })
    expect(refAfter).toBe(refBefore)
    expect(await listVersions({ userDataDir: userData, docPath })).toHaveLength(5)
    await assertStoreInvariants({ userDataDir: userData, docPath })
  })

  it('leaves the external mirror branch untouched', async () => {
    const extRoot = await mkdtemp(join(tmpdir(), 'docver-del-ext-'))
    const extUserData = await mkdtemp(join(tmpdir(), 'docver-del-extud-'))
    try {
      execSync('git init -b main', { cwd: extRoot, stdio: 'ignore' })
      execSync('git config user.email t@t && git config user.name t', {
        cwd: extRoot,
        stdio: 'ignore',
      })
      await writeFile(join(extRoot, 'README.md'), '# test\n')
      execSync('git add -A && git commit -qm init', { cwd: extRoot, stdio: 'ignore' })
      const docPath = join(extRoot, 'docs', 'mirrored.docx')
      await ensureRepo({ userDataDir: extUserData, docPath })
      for (let i = 0; i < 3; i++) {
        await commitVersion({
          userDataDir: extUserData,
          docPath,
          bytes: Buffer.from(`m-${i}`),
          source: 'manual',
        })
      }
      await mirrorToExternalGit(docPath, Buffer.from('m-2'), 'manual')
      const branch = externalMirrorBranch(docPath)
      const countBefore = execSync(`git rev-list --count "${branch}"`, {
        cwd: extRoot,
        encoding: 'utf8',
      }).trim()
      const list = await listVersions({ userDataDir: extUserData, docPath })
      const res = await deleteVersion({
        userDataDir: extUserData,
        docPath,
        oid: list[1]!.oid,
      })
      expect(res.ok).toBe(true)
      const countAfter = execSync(`git rev-list --count "${branch}"`, {
        cwd: extRoot,
        encoding: 'utf8',
      }).trim()
      // design decision: the external repository is not rewritten from here
      expect(countAfter).toBe(countBefore)
      expect(await listVersions({ userDataDir: extUserData, docPath })).toHaveLength(2)
    } finally {
      invalidateExternalGitCache()
      await rm(extUserData, { recursive: true, force: true })
      await rm(extRoot, { recursive: true, force: true })
    }
  })
})
