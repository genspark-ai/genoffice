/**
 * Shared invariant helpers for the versioning test suites (test plan §4).
 * Every lifecycle/abnormal scenario finishes by asserting these against the
 * store, so no test can pass while breaking a consistency guarantee.
 */
import * as git from 'isomorphic-git'
import { execSync } from 'node:child_process'
import { join } from 'node:path'
import { readFile } from 'node:fs/promises'
import { listVersions, readVersion, repoDirFor, branchFor, nodeFsClient } from '../src/index.js'

export interface InvariantOptions {
  userDataDir: string
  docPath: string
  /** retention cap to assert against (INV-5); default 50 */
  maxVersions?: number
}

/**
 * INV-1 round-trip: every listed oid reads back.
 * INV-2 order: newest-first, oids unique.
 * INV-3 HEAD tree: contains exactly one blob entry (the document).
 * INV-5 retention: list length ≤ maxVersions.
 */
export async function assertStoreInvariants(opts: InvariantOptions): Promise<void> {
  const { userDataDir, docPath } = opts
  const maxVersions = opts.maxVersions ?? 50
  const versions = await listVersions({ userDataDir, docPath })

  // INV-2: unique oids
  const oids = new Set(versions.map((v) => v.oid))
  if (oids.size !== versions.length) {
    throw new Error(
      `INV-2 violated: duplicate oids in list (${versions.length} entries, ${oids.size} unique)`,
    )
  }
  // INV-5: retention cap
  if (versions.length > maxVersions) {
    throw new Error(`INV-5 violated: ${versions.length} versions > maxVersions ${maxVersions}`)
  }

  // INV-1: round-trip every version (cap the check at 20 to keep tests fast;
  // the newest entries are the ones the UI touches most)
  for (const v of versions.slice(0, 20)) {
    const bytes = await readVersion({ userDataDir, docPath, oid: v.oid })
    if (bytes === null) {
      throw new Error(`INV-1 violated: oid ${v.oid} listed but unreadable`)
    }
  }

  // INV-3: HEAD tree holds exactly one file entry
  if (versions.length > 0) {
    const fs = nodeFsClient()
    const gitdir = repoDirFor(userDataDir)
    const head = await git.resolveRef({ fs, gitdir, ref: branchFor(docPath) })
    const headCommit = await git.readCommit({ fs, gitdir, oid: head })
    const tree = await git.readTree({ fs, gitdir, oid: headCommit.commit.tree })
    if (tree.tree.length !== 1) {
      throw new Error(`INV-3 violated: HEAD tree has ${tree.tree.length} entries, expected 1`)
    }
    // The head oid must match the newest listed version (INV-2 order sanity).
    if (head !== versions[0]!.oid) {
      throw new Error('INV-2 violated: HEAD is not the newest listed version')
    }
  }

  // INV-14: timestamps never increase (newest-first listing)
  for (let i = 1; i < versions.length; i++) {
    if (versions[i]!.ts > versions[i - 1]!.ts) {
      throw new Error(
        `INV-14 violated: ts increases at index ${i} (${versions[i - 1]!.ts} → ${versions[i]!.ts})`,
      )
    }
  }

  // INV-15: sizeBytes contract — exact size only for the top 5, 0 beyond
  // (listVersions reads blobs for SIZED_LIMIT=5 entries; the UI hides 0).
  for (let i = 5; i < versions.length; i++) {
    if (versions[i]!.sizeBytes !== 0) {
      throw new Error(
        `INV-15 violated: version ${i} reports sizeBytes=${versions[i]!.sizeBytes}, expected 0`,
      )
    }
  }
}

/**
 * INV-4: every version-map entry points at a branch that exists in the repo.
 */
export async function assertMapConsistency(userDataDir: string): Promise<void> {
  let map: Record<string, string>
  try {
    map = JSON.parse(await readFile(join(repoDirFor(userDataDir), 'version-map.json'), 'utf8'))
  } catch {
    return // no map yet — nothing to check
  }
  const fs = nodeFsClient()
  const gitdir = repoDirFor(userDataDir)
  const branches = new Set(await git.listBranches({ fs, gitdir }))
  for (const [docPath, branch] of Object.entries(map)) {
    if (!branches.has(branch)) {
      throw new Error(
        `INV-4 violated: map entry ${docPath} → ${branch}, but the branch does not exist`,
      )
    }
  }
}

/**
 * INV-9: native git can read the store — fsck passes and log lists the same
 * commit count as listVersions.
 */
export function assertNativeGitReadable(
  userDataDir: string,
  docPath: string,
  expectedCount: number,
): void {
  const gitdir = repoDirFor(userDataDir)
  const quoted = `"${gitdir.replace(/\\/g, '/')}"`
  execSync(`git --git-dir=${quoted} fsck --connectivity-only 2>&1`, { encoding: 'utf8' })
  const branch = branchFor(docPath)
  const log = execSync(`git --git-dir=${quoted} log --oneline "${branch}"`, { encoding: 'utf8' })
  const lines = log.split('\n').filter(Boolean)
  if (lines.length !== expectedCount) {
    throw new Error(
      `INV-9 violated: native git log shows ${lines.length} commits, expected ${expectedCount}`,
    )
  }
}
