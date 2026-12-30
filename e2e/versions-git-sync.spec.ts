import { test, expect, type ElectronApplication, type Page } from '@playwright/test'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { execSync } from 'node:child_process'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

/**
 * External-git sync row (design: docs/versions-git-sync-design.md, round-5
 * interview 2026-12-25). The real HTTPS push/pull is manual scenario S17
 * (network + auth are not testable here); these specs prove the panel wiring:
 *  - no external repository → no git row at all;
 *  - a repository without a remote → the row shows, sync disabled;
 *  - a repository with an HTTPS remote → sync enabled;
 *  - "copy path" puts the repository root on the clipboard.
 * One launch per test — the shell holds a single-instance lock, so a second
 * launch right after a close races the lock release (the suite-wide pattern).
 */

/** the shell chrome window that paints the drawer (owns the tab strip) */
async function shellChrome(app: ElectronApplication): Promise<Page> {
  for (const w of app.windows()) {
    if (
      (await w
        .locator('.tab-versions-btn')
        .count()
        .catch(() => 0)) > 0
    )
      return w
  }
  throw new Error(
    `no shell chrome window; windows: ${app
      .windows()
      .map((w) => w.url().slice(0, 60))
      .join(' | ')}`,
  )
}

test('no git row for a document outside any repository', async () => {
  test.setTimeout(300_000)
  const outsideDir = await mkdtemp(join(tmpdir(), 'genoffice-git-outside-'))
  const outsideFile = join(outsideDir, 'note.md')
  await writeFile(outsideFile, '# Outside\n', 'utf8')
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'versions-git-sync-outside',
    openFile: outsideFile,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://markdown/')
    await page.waitForTimeout(2500)
    const chrome = await shellChrome(launched.app)
    await chrome.locator('.tab-versions-btn').click()
    const drawer = chrome.locator('.sv-drawer')
    await expect(drawer).toBeVisible({ timeout: 20_000 })
    await page.waitForTimeout(2000) // let gitInfo settle
    await expect(drawer.locator('.sv-git-row')).toHaveCount(0)
  } finally {
    await closeAndSaveVideo(launched, 'versions-git-sync-outside')
  }
})

test('the git row follows the external repository state', async () => {
  test.setTimeout(300_000)
  const repoDir = await mkdtemp(join(tmpdir(), 'genoffice-git-remote-'))
  execSync('git init -b main', { cwd: repoDir, stdio: 'ignore' })
  const repoFile = join(repoDir, 'note.md')
  await writeFile(repoFile, '# Inside\n', 'utf8')
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'versions-git-sync-repo',
    openFile: repoFile,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://markdown/')
    await page.waitForTimeout(2500)
    const chrome = await shellChrome(launched.app)
    await chrome.locator('.tab-versions-btn').click()
    const drawer = chrome.locator('.sv-drawer')
    await expect(drawer).toBeVisible({ timeout: 20_000 })

    // ── a repository WITHOUT a remote: the row shows, sync disabled ──
    const row = drawer.locator('.sv-git-row')
    await expect(row).toBeVisible({ timeout: 20_000 })
    const syncBtn = row.locator('.sv-git-btn').first()
    await expect(syncBtn).toBeDisabled({ timeout: 10_000 })
    // the repository name is on the row (basename of the temp repo dir)
    await expect(row.locator('.sv-git-path')).toContainText('genoffice-git-remote-', {
      timeout: 5_000,
    })

    // ── an HTTPS remote appears: sync enables; copy-path lands on the
    // MAIN clipboard ──
    execSync('git remote add origin https://github.com/example/repo.git', {
      cwd: repoDir,
      stdio: 'ignore',
    })
    await drawer.locator('.sv-close-btn').click()
    await expect(drawer).toBeHidden({ timeout: 10_000 })
    await chrome.locator('.tab-versions-btn').click()
    await expect(drawer).toBeVisible({ timeout: 20_000 })
    await expect(row.locator('.sv-git-btn').first()).toBeEnabled({ timeout: 20_000 })

    await row.locator('.sv-git-btn').nth(2).click()
    await expect
      .poll(
        async () =>
          (await launched.app.evaluate(({ clipboard }) => clipboard.readText())).toLowerCase(),
        { timeout: 10_000, message: 'the repository path lands on the clipboard' },
      )
      // the handler copies the native Windows path (backslashes) verbatim
      .toContain(repoDir.toLowerCase().slice(0, 30))
  } finally {
    await closeAndSaveVideo(launched, 'versions-git-sync-repo')
  }
})
