import { describe, it, expect, beforeAll, afterAll } from 'vitest'
import { mkdtemp, rm, writeFile } from 'node:fs/promises'
import { execSync } from 'node:child_process'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import {
  findExternalGitRepo,
  externalMirrorBranch,
  mirrorToExternalGit,
  invalidateExternalGitCache,
} from '../src/index.js'

let repoRoot: string

beforeAll(async () => {
  repoRoot = await mkdtemp(join(tmpdir(), 'docver-extrepo-'))
  // init a real git repository with one commit on main
  execSync('git init -b main', { cwd: repoRoot, stdio: 'ignore' })
  execSync('git config user.email t@t && git config user.name t', {
    cwd: repoRoot,
    stdio: 'ignore',
  })
  await writeFile(join(repoRoot, 'README.md'), '# test\n')
  execSync('git add -A && git commit -qm init', { cwd: repoRoot, stdio: 'ignore' })
})

afterAll(async () => {
  invalidateExternalGitCache()
  await rm(repoRoot, { recursive: true, force: true })
})

describe('findExternalGitRepo', () => {
  it('finds the repository root from a file inside it', () => {
    const doc = join(repoRoot, 'docs', 'report.docx')
    expect(findExternalGitRepo(doc)).toBe(repoRoot)
  })

  it('returns null outside any repository', () => {
    expect(findExternalGitRepo(join(tmpdir(), 'no-repo-here', 'x.docx'))).toBeNull()
  })
})

describe('mirrorToExternalGit', () => {
  it('commits to the genoffice branch without touching the working tree', async () => {
    const doc = join(repoRoot, 'docs', 'report.docx')
    const result = await mirrorToExternalGit(doc, Buffer.from('version one'), 'manual')
    expect(result.ok).toBe(true)

    const branch = externalMirrorBranch(doc)
    // the mirror branch exists and holds the file
    const branches = execSync('git branch --format="%(refname:short)"', {
      cwd: repoRoot,
      encoding: 'utf8',
    })
    expect(branches).toContain(branch)
    // the commit is on the mirror branch, not on main
    const log = execSync(`git log --oneline "${branch}"`, { cwd: repoRoot, encoding: 'utf8' })
    expect(log).toContain('genoffice: manual')
    // main is untouched
    const mainLog = execSync('git log --oneline main', { cwd: repoRoot, encoding: 'utf8' })
    expect(mainLog).not.toContain('genoffice')
    // working tree untouched: the file does not exist on disk
    const { existsSync } = await import('node:fs')
    expect(existsSync(doc)).toBe(false)
  })

  it('skips a duplicate commit when bytes are unchanged', async () => {
    const doc = join(repoRoot, 'docs', 'report.docx')
    await mirrorToExternalGit(doc, Buffer.from('version two'), 'manual')
    const before = execSync(`git rev-list --count "${externalMirrorBranch(doc)}"`, {
      cwd: repoRoot,
      encoding: 'utf8',
    }).trim()
    await mirrorToExternalGit(doc, Buffer.from('version two'), 'manual')
    const after = execSync(`git rev-list --count "${externalMirrorBranch(doc)}"`, {
      cwd: repoRoot,
      encoding: 'utf8',
    }).trim()
    expect(after).toBe(before)
  })

  it('returns ok:false outside a repository', async () => {
    const result = await mirrorToExternalGit(
      join(tmpdir(), 'no-repo-x', 'y.docx'),
      Buffer.from('x'),
      'manual',
    )
    expect(result.ok).toBe(false)
  })
})
