/**
 * BH-D (test plan §7): pruneVersions atomicity.
 *
 * Current implementation deletes the branch ref FIRST, then rebuilds the
 * surviving chain. A crash between deleteRef and the first writeRef loses the
 * branch ref entirely (the loose objects survive until gc, but nothing points
 * at them). This test simulates that crash: writeCommit throws mid-chain.
 *
 * Expected (after fix: build the chain first, swap the ref once):
 * the old branch ref stays intact when any writeCommit fails, so the history
 * is never lost — at worst the prune did not happen.
 */
import { describe, it, expect, beforeAll, afterAll, vi } from 'vitest'
import { mkdtemp, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'

// Failure-injection control: the mocked writeCommit counts real calls and
// throws once the budget is exceeded, simulating a crash mid-prune.
const ctrl = vi.hoisted(() => ({ failAfter: Number.POSITIVE_INFINITY, calls: 0 }))

vi.mock('isomorphic-git', async (importOriginal) => {
  const actual = await importOriginal<typeof import('isomorphic-git')>()
  return {
    ...actual,
    writeCommit: async (...args: Parameters<typeof actual.writeCommit>) => {
      ctrl.calls++
      if (ctrl.calls > ctrl.failAfter) throw new Error('simulated crash mid-prune')
      return actual.writeCommit(...args)
    },
  }
})

import * as git from 'isomorphic-git'
import {
  ensureRepo,
  commitVersion,
  listVersions,
  pruneVersions,
  repoDirFor,
  branchFor,
  nodeFsClient,
} from '../src/index.js'

let userData: string
const docPath = join(tmpdir(), 'docs', 'prune-atomic.docx')

beforeAll(async () => {
  userData = await mkdtemp(join(tmpdir(), 'docver-prune-atomic-'))
})

afterAll(async () => {
  await rm(userData, { recursive: true, force: true })
  vi.unstubAllGlobals?.()
})

describe('pruneVersions atomicity (BH-D)', () => {
  it('keeps the old branch ref intact when the rebuild crashes mid-chain', async () => {
    const opts = { userDataDir: userData, docPath }
    await ensureRepo(opts)
    for (let i = 0; i < 10; i++) {
      await commitVersion({ ...opts, bytes: Buffer.from(`v${i}`), source: 'manual' })
    }
    expect(await listVersions(opts)).toHaveLength(10)
    const headBefore = await git.resolveRef({
      fs: nodeFsClient(),
      gitdir: repoDirFor(userData),
      ref: branchFor(docPath),
    })
    expect(headBefore).toBeTruthy()

    // Crash after 2 successful writeCommit calls: the chain rebuild dies.
    ctrl.calls = 0
    ctrl.failAfter = 2
    const result = await pruneVersions({
      ...opts,
      maxAgeMs: Number.MAX_SAFE_INTEGER,
      maxVersions: 4,
      keepNewest: 3,
      keepOldest: 1,
    })
    ctrl.failAfter = Number.POSITIVE_INFINITY
    expect(result).toEqual({ removed: 0 })

    // The branch ref must still point at the original head: a failed prune
    // may not destroy the history it was meant to shrink.
    const fs = nodeFsClient()
    const gitdir = repoDirFor(userData)
    const headAfter = await git.resolveRef({ fs, gitdir, ref: branchFor(docPath) })
    expect(headAfter).toBe(headBefore)

    // And the full history is still listable/readable.
    const versions = await listVersions(opts)
    expect(versions).toHaveLength(10)
    expect(versions[0]!.oid).toBe(headBefore)
  })

  it('still prunes normally when nothing crashes', async () => {
    ctrl.calls = 0
    ctrl.failAfter = Number.POSITIVE_INFINITY
    const result = await pruneVersions({
      userDataDir: userData,
      docPath,
      maxAgeMs: Number.MAX_SAFE_INTEGER,
      maxVersions: 4,
      keepNewest: 3,
      keepOldest: 1,
    })
    // BH-S policy: newest-4 window + base floor → 5 survivors of 10.
    expect(result.removed).toBe(5)
    const versions = await listVersions({ userDataDir: userData, docPath })
    expect(versions).toHaveLength(5)
  })
})
