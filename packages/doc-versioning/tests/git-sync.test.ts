/**
 * Mirror sync with the external repository's remote (design:
 * docs/versions-git-sync-design.md, round-5 interview 2026-12-25).
 *
 * Transport note: isomorphic-git's push/fetch speak HTTP(S) only (the http
 * client is injected), so the unit tests stub the transport and exercise the
 * ORCHESTRATION against real repositories with real commits: push bookkeeping
 * and rejection handling, fetch-driven fast-forward of local mirror branches,
 * diverged-branch reporting without merge or rewrite. Real HTTPS push/pull
 * (GitHub/GitLab, auth dialog) is manual scenario S17.
 */
import { describe, it, expect, beforeAll, afterAll, beforeEach, vi } from 'vitest'
import { mkdirSync } from 'node:fs'
import { mkdtemp, rm, writeFile, mkdir } from 'node:fs/promises'
import { execSync } from 'node:child_process'
import { tmpdir } from 'node:os'
import { join } from 'node:path'

// Transport stubs: push records refs and can reject per-ref; fetch "moves"
// refs per fetchMoves using the REAL resolveRef/writeRef, so the sync
// orchestration sees genuine remote-tracking state.
const ctrl = vi.hoisted(() => ({
  pushRefs: [] as string[],
  pushFail: new Set<string>(),
  fetchMoves: [] as Array<{ from: string; to: string }>,
}))

vi.mock('isomorphic-git', async (importOriginal) => {
  const actual = await importOriginal<typeof import('isomorphic-git')>()
  return {
    ...actual,
    push: async (opts: { ref?: string }) => {
      const ref = String(opts?.ref ?? '')
      ctrl.pushRefs.push(ref)
      if (ctrl.pushFail.has(ref)) throw new Error('rejected (non-fast-forward)')
    },
    fetch: async (opts: { fs: unknown; gitdir: string }) => {
      for (const move of ctrl.fetchMoves) {
        const oid = await actual.resolveRef({
          fs: opts.fs as never,
          gitdir: opts.gitdir,
          ref: move.from,
        })
        await actual.writeRef({
          fs: opts.fs as never,
          gitdir: opts.gitdir,
          ref: move.to,
          value: oid,
          force: true,
        })
      }
    },
  }
})

import {
  listExternalRemotes,
  listMirrorBranches,
  syncMirrorBranches,
} from '../src/index.js'

let workRoot: string

function gitInitRepo(cwd: string): void {
  // execSync on a missing cwd fails with a confusing ENOENT — create first
  mkdirSync(cwd, { recursive: true })
  execSync('git init -b main', { cwd, stdio: 'ignore' })
  execSync('git config user.email t@t && git config user.name t', {
    cwd,
    stdio: 'ignore',
  })
}

beforeAll(async () => {
  workRoot = await mkdtemp(join(tmpdir(), 'docver-gitsync-'))
})

afterAll(async () => {
  await rm(workRoot, { recursive: true, force: true })
})

beforeEach(() => {
  ctrl.pushRefs.length = 0
  ctrl.pushFail.clear()
  ctrl.fetchMoves.length = 0
})

describe('listExternalRemotes', () => {
  it('parses remote names from .git/config', async () => {
    const root = join(workRoot, 'cfg-repo')
    await mkdir(join(root, '.git'), { recursive: true })
    await writeFile(
      join(root, '.git', 'config'),
      [
        '[core]',
        '\trepositoryformatversion = 0',
        '[remote "origin"]',
        '\turl = https://github.com/example/repo.git',
        '\tfetch = +refs/heads/*:refs/remotes/origin/*',
        '[remote "backup"]',
        '\turl = https://backup.example/repo.git',
        '[branch "main"]',
        '\tremote = origin',
        '',
      ].join('\n'),
      'utf8',
    )
    expect(await listExternalRemotes(root)).toEqual(['origin', 'backup'])
  })

  it('returns [] without remotes or without a .git directory', async () => {
    const root = join(workRoot, 'cfg-empty')
    await mkdir(join(root, '.git'), { recursive: true })
    await writeFile(join(root, '.git', 'config'), '[core]\n\tbare = false\n', 'utf8')
    expect(await listExternalRemotes(root)).toEqual([])
    expect(await listExternalRemotes(join(workRoot, 'cfg-nowhere'))).toEqual([])
  })
})

describe('listMirrorBranches', () => {
  it('lists genoffice/* branches only', async () => {
    const root = join(workRoot, 'branches')
    gitInitRepo(root)
    await writeFile(join(root, 'README.md'), '# t\n', 'utf8')
    execSync('git add -A && git commit -qm init', { cwd: root, stdio: 'ignore' })
    execSync('git branch genoffice/one && git branch genoffice/two && git branch other', {
      cwd: root,
      stdio: 'ignore',
    })
    expect(await listMirrorBranches(root)).toEqual(['genoffice/one', 'genoffice/two'])
  })

  it('returns [] for a repository without .git', async () => {
    expect(await listMirrorBranches(join(workRoot, 'no-git-here'))).toEqual([])
  })
})

describe('syncMirrorBranches', () => {
  it('pushes every genoffice/* branch and records the refs', async () => {
    const root = join(workRoot, 'push-repo')
    gitInitRepo(root)
    await writeFile(join(root, 'README.md'), '# t\n', 'utf8')
    execSync('git add -A && git commit -qm init', { cwd: root, stdio: 'ignore' })
    execSync('git branch genoffice/one && git branch genoffice/two', {
      cwd: root,
      stdio: 'ignore',
    })
    const res = await syncMirrorBranches({ repoRoot: root, remote: 'origin' })
    expect(res.ok).toBe(true)
    expect(res.pushed?.sort()).toEqual(['genoffice/one', 'genoffice/two'])
    expect(ctrl.pushRefs.sort()).toEqual([
      'refs/heads/genoffice/one',
      'refs/heads/genoffice/two',
    ])
  })

  it('fast-forwards a local branch the remote moved forward', async () => {
    const root = join(workRoot, 'ff-repo')
    gitInitRepo(root)
    await writeFile(join(root, 'README.md'), '# t\n', 'utf8')
    execSync('git add -A && git commit -qm init', { cwd: root, stdio: 'ignore' })
    execSync('git branch genoffice/one', { cwd: root, stdio: 'ignore' })
    const localA = execSync('git rev-parse genoffice/one', {
      cwd: root,
      encoding: 'utf8',
    }).trim()

    // "the remote moved forward": a descendant commit B of A exists; the
    // stubbed fetch lands it at refs/remotes/origin/genoffice/one via a
    // stable branch ref (resolved at fetch time)
    await writeFile(join(root, 'second.txt'), 'second\n', 'utf8')
    execSync('git add -A && git commit -qm second', { cwd: root, stdio: 'ignore' })
    const remoteB = execSync('git rev-parse HEAD', { cwd: root, encoding: 'utf8' }).trim()
    execSync('git reset --hard main', { cwd: root, stdio: 'ignore' })
    execSync(`git branch -f ff-remote-tip ${remoteB}`, { cwd: root, stdio: 'ignore' })
    ctrl.fetchMoves.push({
      from: 'refs/heads/ff-remote-tip',
      to: 'refs/remotes/origin/genoffice/one',
    })

    const res = await syncMirrorBranches({ repoRoot: root, remote: 'origin' })
    expect(res.ok).toBe(true)
    expect(res.pulled).toContain('genoffice/one')
    const nowOid = execSync('git rev-parse genoffice/one', {
      cwd: root,
      encoding: 'utf8',
    }).trim()
    expect(nowOid).toBe(remoteB)
    expect(nowOid).not.toBe(localA)
  })

  it('reports diverged branches without merging or rewriting them', async () => {
    const root = join(workRoot, 'diverge-repo')
    gitInitRepo(root)
    await writeFile(join(root, 'README.md'), '# t\n', 'utf8')
    execSync('git add -A && git commit -qm init', { cwd: root, stdio: 'ignore' })
    execSync('git branch genoffice/two', { cwd: root, stdio: 'ignore' })
    // this machine's unpushed commit ON the mirror branch (two = M, child of A0)
    execSync('git checkout genoffice/two', { cwd: root, stdio: 'ignore' })
    await writeFile(join(root, 'mine.txt'), 'mine\n', 'utf8')
    execSync('git add -A && git commit -qm mine', { cwd: root, stdio: 'ignore' })
    const localOid = execSync('git rev-parse genoffice/two', {
      cwd: root,
      encoding: 'utf8',
    }).trim()
    // the remote tip: another machine's SIBLING commit (T — child of A0, NOT
    // of M), so the branches truly diverge
    execSync('git checkout main', { cwd: root, stdio: 'ignore' })
    execSync('git checkout -b remote-sim', { cwd: root, stdio: 'ignore' })
    await writeFile(join(root, 'theirs.txt'), 'theirs\n', 'utf8')
    execSync('git add -A && git commit -qm theirs', { cwd: root, stdio: 'ignore' })
    ctrl.fetchMoves.push({
      from: 'refs/heads/remote-sim',
      to: 'refs/remotes/origin/genoffice/two',
    })

    const res = await syncMirrorBranches({ repoRoot: root, remote: 'origin' })
    expect(res.diverged).toContain('genoffice/two')
    expect(res.pulled ?? []).not.toContain('genoffice/two')
    // neither side's history touched: the local branch still points at the
    // local commit carrying ONLY mine.txt
    const stillOid = execSync('git rev-parse genoffice/two', {
      cwd: root,
      encoding: 'utf8',
    }).trim()
    expect(stillOid).toBe(localOid)
    const tree = execSync('git cat-file -p "genoffice/two^{tree}"', {
      cwd: root,
      encoding: 'utf8',
    })
    expect(tree).toContain('mine.txt')
    expect(tree).not.toContain('theirs.txt')
  })

  it('survives one rejected push without sinking the rest', async () => {
    const root = join(workRoot, 'reject-repo')
    gitInitRepo(root)
    await writeFile(join(root, 'README.md'), '# t\n', 'utf8')
    execSync('git add -A && git commit -qm init', { cwd: root, stdio: 'ignore' })
    execSync('git branch genoffice/ok && git branch genoffice/bad', {
      cwd: root,
      stdio: 'ignore',
    })
    ctrl.pushFail.add('refs/heads/genoffice/bad')
    const res = await syncMirrorBranches({ repoRoot: root, remote: 'origin' })
    expect(res.ok).toBe(false)
    expect(res.pushed).toContain('genoffice/ok')
    expect(res.pushed ?? []).not.toContain('genoffice/bad')
    expect(res.error).toContain('genoffice/bad')
  })
})
