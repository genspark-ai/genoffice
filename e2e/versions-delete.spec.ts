import { test, expect, type ElectronApplication, type Page } from '@playwright/test'
import { mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { listVersions, readVersion } from '@genoffice/doc-versioning'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

/**
 * Version deletion (design: docs/versions-delete-design.md, 2026-12-25) — the
 * e2e gate on top of the unit coverage (delete-version.test.ts: base
 * protection, oid stability, atomicity, mirror untouched). What only the real
 * panel proves:
 *  - markdown history starts empty (no-HEAD baseline): the FIRST save creates
 *    the first version, which then acts as the protected base;
 *  - the base (oldest) version carries no trash button — the protected floor
 *    is visible in the UI, not just enforced in the store;
 *  - deleting a middle version goes through the inline confirm and shrinks
 *    the timeline without any click;
 *  - the store contract after a UI delete: deleted oid gone, base oid stable,
 *    the newer version moved (chain rebuild), the newest still carries the
 *    edit, and the disk document is untouched.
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

test('delete a middle version from the unified panel', async () => {
  test.setTimeout(300_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-versions-delete-'))
  const filePath = join(dir, 'note.md')
  await writeFile(filePath, '# Unified\n\nbase text\n', 'utf8')

  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'versions-delete',
    openFile: filePath,
  })
  try {
    const { app } = launched
    const page = await waitForPageWithUrl(app, '://markdown/')
    await page.waitForTimeout(2500)

    // open the drawer the way a user does: the clock on the tab strip
    const chrome = await shellChrome(app)
    await chrome.locator('.tab-versions-btn').click()
    const drawer = chrome.locator('.sv-drawer')
    await expect(drawer).toBeVisible({ timeout: 20_000 })
    await expect(drawer.locator('.sv-commit-input').first()).toBeVisible({ timeout: 10_000 })

    // no-HEAD baseline: the history starts empty, the first save opens it
    const countNodes = async (): Promise<number> => drawer.locator('.sv-node').count()
    await expect.poll(countNodes, { timeout: 15_000, message: 'history starts empty' }).toBe(0)

    // three saved edits → three versions (list order: newest first)
    await page.locator('.doc-editor').click()
    await page.keyboard.type(' ONE', { delay: 10 })
    await page.keyboard.press('Control+s')
    await expect.poll(countNodes, { timeout: 30_000, message: 'first version appears' }).toBe(1)
    await page.keyboard.type(' TWO', { delay: 10 })
    await page.keyboard.press('Control+s')
    await expect.poll(countNodes, { timeout: 30_000, message: 'second version appears' }).toBe(2)
    await page.keyboard.type(' THREE', { delay: 10 })
    await page.keyboard.press('Control+s')
    await expect.poll(countNodes, { timeout: 30_000, message: 'third version appears' }).toBe(3)

    // UI contract: the base (oldest, last in the list) has no trash; newer
    // versions do
    await expect(drawer.locator('.sv-node').last().locator('.sv-delete-btn')).toHaveCount(0)
    await expect(drawer.locator('.sv-node').nth(1).locator('.sv-delete-btn')).toHaveCount(1)
    await expect(drawer.locator('.sv-node').nth(0).locator('.sv-delete-btn')).toHaveCount(1)

    const before = await listVersions({ userDataDir: launched.userDataDir, docPath: filePath })
    expect(before).toHaveLength(3)
    const [oid3, oid2, oid1] = before.map((v) => v.oid) as [string, string, string]
    const baseOid = oid1 // the first save is the protected base

    // delete the MIDDLE version (second node in newest-first order)
    const middle = drawer.locator('.sv-node').nth(1)
    await middle.hover()
    await middle.locator('.sv-delete-btn').click()
    const confirm = drawer.locator('.sv-confirm-delete')
    await expect(confirm).toBeVisible({ timeout: 5_000 })
    await confirm.locator('.sv-delete-confirm-btn').click()

    // the timeline shrinks to two; the confirm closes
    await expect.poll(countNodes, { timeout: 30_000, message: 'list shrinks after delete' }).toBe(2)
    await expect(confirm).toBeHidden({ timeout: 5_000 })

    // store contract: the deleted oid is gone, the base keeps its oid, the
    // version newer than the deletion point moved (chain rebuild)
    const after = await listVersions({ userDataDir: launched.userDataDir, docPath: filePath })
    expect(after).toHaveLength(2)
    const afterOids = after.map((v) => v.oid)
    expect(afterOids).not.toContain(oid2)
    expect(afterOids).toContain(baseOid)
    expect(afterOids).not.toContain(oid3)

    // the newest surviving version still carries the last edit…
    const headBytes = await readVersion({
      userDataDir: launched.userDataDir,
      docPath: filePath,
      oid: after[0]!.oid,
    })
    expect(headBytes ? Buffer.from(headBytes).toString('utf8') : '').toContain('THREE')
    // …and a delete never touches the document on disk
    const disk = await readFile(filePath, 'utf8')
    expect(disk).toContain('THREE')
  } finally {
    await closeAndSaveVideo(launched, 'versions-delete')
  }
})
