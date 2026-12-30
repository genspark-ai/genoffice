import { test, expect } from '@playwright/test'
import { mkdtemp, writeFile, readFile } from 'node:fs/promises'
import { execSync } from 'node:child_process'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { branchFor, repoNameFor } from '@genoffice/doc-versioning'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

/**
 * Versioning for non-docx documents (user question, 2026-12-24): do the
 * markdown and html save pipelines actually feed the git-backed store?
 *
 * The hook lives in each app's main process (markdown-main / html-main call
 * versionCommit after writeTextAtomic). These specs drive the real apps and
 * then read the store back with plain git: the branch for the document path
 * must exist and its newest blob must carry the saved bytes.
 *
 * sheets / slides / pdf / whiteboard are verified at code level:
 *  - sheets: commit only on the plain path (encrypted saves skip it);
 *  - slides: encrypted pptx cannot be opened at all, so no ciphertext path;
 *  - pdf: writePdfAtomically passes isEncryptedPdfBytes;
 *  - whiteboard/markdown/html: commit the encoded text/JSON they just wrote.
 */

function storeShow(userDataDir: string, docPath: string): string {
  const gitdir = join(userDataDir, 'doc-versions.git')
  const branch = branchFor(docPath)
  const name = repoNameFor(docPath)
  return execSync(`git --git-dir="${gitdir.replace(/\\/g, '/')}" show "${branch}:${name}"`, {
    encoding: 'utf8',
  })
}

function storeCount(userDataDir: string, docPath: string): number {
  const gitdir = join(userDataDir, 'doc-versions.git')
  const branch = branchFor(docPath)
  const out = execSync(
    `git --git-dir="${gitdir.replace(/\\/g, '/')}" rev-list --count "${branch}"`,
    { encoding: 'utf8' },
  ).trim()
  return Number(out)
}

test('markdown save feeds the version store with the saved text', async () => {
  test.setTimeout(180_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-versions-md-'))
  const mdPath = join(dir, 'note.md')
  await writeFile(mdPath, '# Original\n\ntext before the edit\n', 'utf8')

  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'versions-non-docx-md',
    openFile: mdPath,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://markdown/')
    await expect(page.locator('.doc-editor')).toBeVisible({ timeout: 30_000 })
    await page.locator('.doc-editor').click()
    await page.keyboard.type('\n\nMD-VERSION-MARKER', { delay: 15 })
    await page.keyboard.press('Control+s')

    // the store must carry the saved bytes on the document's branch
    await expect
      .poll(
        () => {
          try {
            return storeCount(launched.userDataDir, mdPath)
          } catch {
            return 0
          }
        },
        { timeout: 30_000 },
      )
      .toBeGreaterThanOrEqual(1)
    expect(storeShow(launched.userDataDir, mdPath)).toContain('MD-VERSION-MARKER')
    // the file on disk matches (the commit is of the bytes that landed)
    expect(await readFile(mdPath, 'utf8')).toContain('MD-VERSION-MARKER')
  } finally {
    await closeAndSaveVideo(launched, 'versions-non-docx-md')
  }
})

test('html save feeds the version store with the saved source', async () => {
  test.setTimeout(180_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-versions-html-'))
  const htmlPath = join(dir, 'page.html')
  await writeFile(htmlPath, '<p>Original</p>\n', 'utf8')

  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'versions-non-docx-html',
    openFile: htmlPath,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://html/')
    // html opens in preview; the source pane holds the editable CodeMirror
    await page.locator('.rb-view', { hasText: /Source/ }).click()
    const source = page.locator('.source-editor .cm-content')
    await expect(source).toBeVisible({ timeout: 30_000 })
    await source.click()
    await page.keyboard.type('\n<!-- HTML-VERSION-MARKER -->\n', { delay: 15 })
    await page.keyboard.press('Control+s')

    await expect
      .poll(
        () => {
          try {
            return storeCount(launched.userDataDir, htmlPath)
          } catch {
            return 0
          }
        },
        { timeout: 30_000 },
      )
      .toBeGreaterThanOrEqual(1)
    expect(storeShow(launched.userDataDir, htmlPath)).toContain('HTML-VERSION-MARKER')
    expect(await readFile(htmlPath, 'utf8')).toContain('HTML-VERSION-MARKER')
  } finally {
    await closeAndSaveVideo(launched, 'versions-non-docx-html')
  }
})
