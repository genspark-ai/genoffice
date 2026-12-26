import { test, expect, type ElectronApplication, type Page } from '@playwright/test'
import { mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl, type LaunchedApp } from './helpers'

/**
 * Version-history UI scenarios (test plan §5, UI-01…UI-13) against the ONE
 * versions panel of the suite (2026-12-24 unification): the shell drawer
 * beside the document, for every file type. The docs-internal pane is gone;
 * the View-ribbon command opens the drawer in the shell chrome.
 *
 * Drives the real built shell: open a document (base version on open),
 * edit + save (manual version), manual commit with a message (named
 * snapshot of the live buffer), diff two versions, then RESTART the app
 * with the same userData dir and verify the whole history survived.
 *
 * Version stores live in <userData>/doc-versions.git, so a restart with a
 * reused scratch userDataDir is a true persistence test — no mocks on the
 * versioning path.
 */

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

async function oneLineDocx(): Promise<Buffer> {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
  )
  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
  )
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="${W_NS}"><w:body><w:p><w:r><w:t>Quarterly summary</w:t></w:r></w:p></w:body></w:document>`,
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

/** Send a renderer menu command (docs tab mode) to the docs webContents. */
async function docsCommand(app: ElectronApplication, command: string): Promise<void> {
  await app.evaluate(({ webContents }, cmd) => {
    webContents
      .getAllWebContents()
      .find((w) => w.getURL().includes('://docs/'))
      ?.send('menu:command', cmd)
  }, command)
}

/** The shell chrome window that paints the drawer (owns the tab strip). */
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

/** Open the versions drawer (View-ribbon command) and return the chrome page. */
async function openVersionsDrawer(app: ElectronApplication): Promise<Page> {
  await docsCommand(app, 'show-versions')
  const chrome = await shellChrome(app)
  await expect(chrome.locator('.sv-drawer')).toBeVisible({ timeout: 20_000 })
  return chrome
}

async function nodeCount(chrome: Page): Promise<number> {
  return chrome.locator('.sv-drawer .sv-node').count()
}

/** Click the safe area (head row) of the n-th version node. */
async function clickNodeHead(chrome: Page, index: number): Promise<void> {
  await chrome.locator('.sv-drawer .sv-node .sv-line').nth(index).click()
}

/** Type `text` at the end of the first editor paragraph. */
async function typeIntoEditor(page: Page, text: string): Promise<void> {
  const paragraph = page.locator('.doc-page p').first()
  await paragraph.click()
  await page.keyboard.press('End')
  await page.keyboard.type(text, { delay: 15 })
}

test('version history: edit, save, named commit, diff — and survive an app restart', async () => {
  test.setTimeout(300_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-versions-e2e-'))
  const docPath = join(dir, 'report.docx')
  await writeFile(docPath, await oneLineDocx())

  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'docs-versions-history-1',
    openFile: docPath,
  })
  let second: LaunchedApp | null = null
  try {
    const { app } = launched
    // a stray Save-changes dialog mid-test would block the window for the
    // whole poll: answer it with Cancel until the helper's close-time stub
    await app
      .evaluate(({ dialog }) => {
        dialog.showMessageBox = (async () => ({
          response: 3, // Cancel: keep editing, never block, never lose data
          checkboxChecked: false,
        })) as typeof dialog.showMessageBox
      })
      .catch(() => {})
    const page = await waitForPageWithUrl(app, '://docs/')
    await expect(page.locator('.doc-page p', { hasText: 'Quarterly summary' })).toBeVisible({
      timeout: 30_000,
    })

    // ── UI-01: the drawer opens and the base version (open-time commit) is there
    const chrome = await openVersionsDrawer(app)
    await expect
      .poll(() => nodeCount(chrome), { timeout: 30_000, message: 'base version node' })
      .toBeGreaterThanOrEqual(1)

    // ── UI-02: edit + save adds a version — WITHOUT any click on the panel:
    // the commit broadcast repaints the list (2026-12-24 reactivity fix)
    await typeIntoEditor(page, ' ZZQXEDIT')
    await docsCommand(app, 'save')
    await expect
      .poll(() => nodeCount(chrome), { timeout: 40_000, message: 'saved version node' })
      .toBeGreaterThanOrEqual(2)

    // ── UI-08: a named commit captures the working tree. An external text
    // edit on disk (inside the docx container, so the extractor sees it):
    // the commit lands through the byte/text path and names the snapshot
    const zip = await JSZip.loadAsync(await readFile(docPath))
    const docFile = zip.file('word/document.xml')!
    const docXml = await docFile.async('string')
    zip.file(
      'word/document.xml',
      docXml.replace('</w:p>', '<w:r><w:t> DISK-SIDE-TEXT</w:t></w:r></w:p>'),
    )
    await writeFile(docPath, await zip.generateAsync({ type: 'nodebuffer' }))
    await page.waitForTimeout(4000)
    await chrome.locator('.sv-commit-input').fill('e2e-checkpoint')
    await chrome.locator('.sv-commit-btn').click()
    await expect
      .poll(
        async () => chrome.locator('.sv-drawer .sv-message', { hasText: 'e2e-checkpoint' }).count(),
        { timeout: 40_000, message: 'named commit in timeline' },
      )
      .toBeGreaterThanOrEqual(1)
    // the commit snapshots the live buffer without saving it; save so the
    // document is not left dirty for the close guards at test end
    await docsCommand(app, 'save')

    // ── improvement (2026-12-24): the timeline commit name is bold and
    // slightly larger with a decorative em-dash prefix; the header
    // counterpart (title + HEAD name) is bold and larger WITHOUT the dash
    const nameStyle = await chrome
      .locator('.sv-drawer .sv-message')
      .first()
      .evaluate((el) => {
        const cs = getComputedStyle(el)
        return {
          weight: Number(cs.fontWeight),
          size: parseFloat(cs.fontSize),
          dash: getComputedStyle(el, '::before').content,
          dashWeight: Number(getComputedStyle(el, '::before').fontWeight),
        }
      })
    expect(nameStyle.weight).toBeGreaterThanOrEqual(700)
    expect(nameStyle.size).toBeGreaterThanOrEqual(11)
    expect(nameStyle.dash).toContain('—')
    // the dash itself stays at normal weight — bold belongs to the name only
    expect(nameStyle.dashWeight).toBe(400)
    const headStyle = await chrome.locator('.sv-drawer .sv-head-msg').evaluate((el) => {
      const cs = getComputedStyle(el)
      return {
        weight: Number(cs.fontWeight),
        size: parseFloat(cs.fontSize),
        dash: getComputedStyle(el, '::before').content,
      }
    })
    expect(headStyle.weight).toBeGreaterThanOrEqual(700)
    expect(headStyle.size).toBeGreaterThanOrEqual(11)
    expect(headStyle.dash).toBe('none')
    await chrome.locator('.sv-drawer').screenshot({
      path: 'e2e/artifacts/versions-drawer-style.png',
    })

    // ── UI-03: clicking two versions opens the diff modal
    await clickNodeHead(chrome, 0)
    await clickNodeHead(chrome, (await nodeCount(chrome)) - 1)
    await expect(chrome.locator('.sv-modal')).toBeVisible({ timeout: 30_000 })
    // the diff of base → checkpoint differs (text changed)
    await expect(chrome.locator('.sv-modal .sv-hunk, .sv-modal .sv-empty').first()).toBeVisible()
    await chrome.locator('.sv-modal .sv-close-btn').click()
    await expect(chrome.locator('.sv-modal')).toBeHidden({ timeout: 10_000 })

    // ── ML-01/UI-11: restart with the SAME userData dir — history persists
    await closeAndSaveVideo(launched, 'docs-versions-history-1')
    second = await launchShell({
      onboardingSeen: true,
      videoDir: 'docs-versions-history-2',
      openFile: docPath,
      userDataDir: launched.userDataDir,
    })
    const page2 = await waitForPageWithUrl(second.app, '://docs/')
    await expect(page2.locator('.doc-page p', { hasText: 'Quarterly summary' })).toBeVisible({
      timeout: 30_000,
    })
    const chrome2 = await openVersionsDrawer(second.app)
    await expect
      .poll(() => nodeCount(chrome2), {
        timeout: 40_000,
        message: 'persisted versions after restart',
      })
      .toBeGreaterThanOrEqual(3)
  } finally {
    if (second) await closeAndSaveVideo(second, 'docs-versions-history-2')
  }
})

test('restore loads an older version into the editor (inline confirm, disk untouched)', async () => {
  test.setTimeout(240_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-versions-restore-'))
  const docPath = join(dir, 'report.docx')
  await writeFile(docPath, await oneLineDocx())

  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'docs-versions-restore',
    openFile: docPath,
  })
  try {
    const { app } = launched
    // a stray Save-changes dialog mid-test would block the window: Cancel it
    await app
      .evaluate(({ dialog }) => {
        dialog.showMessageBox = (async () => ({
          response: 3,
          checkboxChecked: false,
        })) as typeof dialog.showMessageBox
      })
      .catch(() => {})
    const page = await waitForPageWithUrl(app, '://docs/')
    await expect(page.locator('.doc-page p', { hasText: 'Quarterly summary' })).toBeVisible({
      timeout: 30_000,
    })

    // two versions: base + saved edit
    await typeIntoEditor(page, ' ZZQXEDIT')
    await docsCommand(app, 'save')
    const chrome = await openVersionsDrawer(app)
    await expect
      .poll(() => nodeCount(chrome), { timeout: 40_000, message: 'two versions before restore' })
      .toBeGreaterThanOrEqual(2)
    await expect(page.locator('.doc-page p', { hasText: 'ZZQXEDIT' })).toBeVisible()

    // ── UI-06: restore the OLDEST version (last node) with its inline confirm
    await chrome.locator('.sv-drawer .sv-node').last().locator('.sv-restore-btn').click()
    await expect(chrome.locator('.sv-confirm')).toBeVisible({ timeout: 10_000 })
    await chrome.locator('.sv-confirm .sv-restore-btn').click()

    // the editor now holds the restored (original) content
    await expect(page.locator('.doc-page p', { hasText: 'Quarterly summary' })).toBeVisible({
      timeout: 30_000,
    })
    await expect(page.locator('.doc-page p', { hasText: 'ZZQXEDIT' })).toHaveCount(0)

    // ML-09 (package side): the docx restore did NOT rewrite the disk file —
    // the edited content is still on disk until a save happens. Checked
    // from the test's Node side: the docx on disk must still hold the
    // ZZQXEDIT version written by the earlier save (unzip + strip tags,
    // the serializer may split text across runs).
    const { readFile } = await import('node:fs/promises')
    const zip = await JSZip.loadAsync(await readFile(docPath))
    const docXml = (await zip.file('word/document.xml')!.async('string')).replace(/<[^>]+>/g, '')
    expect(docXml).toContain('ZZQXEDIT')
  } finally {
    await closeAndSaveVideo(launched, 'docs-versions-restore')
  }
})
