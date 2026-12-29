import { test, expect, type ElectronApplication, type Page } from '@playwright/test'
import { mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import { randomUUID } from 'node:crypto'
import { blankXlsxBuffer } from '@genoffice/xlsx-gateway/gateway/csv-import-xlsx'
import { blankBoard } from '../apps/whiteboard/src/shared/board'
import { listVersions, readVersion } from '@genoffice/doc-versioning'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

/**
 * Deep scenarios beyond the per-format unified matrix (2026-12-24 audit):
 *  - edits + +N/−N + diffs work IMMEDIATELY on a brand-new document with no
 *    history (empty baseline), before the first commit;
 *  - the drawer follows tab switches and newly opened documents;
 *  - the diff modal keeps the old docs pane's full DiffViewer features:
 *    unified/split modes, checkpoint selects, swap, in-diff search, stats;
 *  - closing the version diff clears the checkpoint selection.
 */

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

async function oneLineDocx(text = 'Quarterly summary'): Promise<Buffer> {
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
    `<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="${W_NS}"><w:body><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:body></w:document>`,
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

async function shellChrome(app: ElectronApplication): Promise<Page> {
  const deadline = Date.now() + 20_000
  for (;;) {
    for (const w of app.windows()) {
      if (
        (await w
          .locator('.tab-versions-btn')
          .count()
          .catch(() => 0)) > 0
      )
        return w
    }
    if (Date.now() >= deadline) throw new Error('no shell chrome window')
    await app.waitForEvent('window', { timeout: 300 }).catch(() => {})
  }
}

/** wait for a page with the URL that is NOT one of the already-known pages */
async function waitForNewPageWithUrl(
  app: ElectronApplication,
  urlPart: string,
  exclude: Page[],
  timeoutMs = 30_000,
): Promise<Page> {
  const deadline = Date.now() + timeoutMs
  for (;;) {
    for (const candidate of app.windows()) {
      if (exclude.includes(candidate)) continue
      if (candidate.url().includes(urlPart)) return candidate
      const href = await candidate.evaluate(() => window.location.href).catch(() => '')
      if (href.includes(urlPart)) return candidate
    }
    const remaining = deadline - Date.now()
    if (remaining <= 0) throw new Error(`No NEW page with URL containing "${urlPart}"`)
    await app.waitForEvent('window', { timeout: Math.min(remaining, 500) }).catch(() => {})
  }
}

async function docsCommand(app: ElectronApplication, command: string): Promise<void> {
  await app.evaluate(({ webContents }, cmd) => {
    webContents
      .getAllWebContents()
      .find((w) => w.getURL().includes('://docs/'))
      ?.send('menu:command', cmd)
  }, command)
}

test('new document with NO history: edits, stats and diff work before the first commit (markdown)', async () => {
  test.setTimeout(240_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-deep-md-'))
  const filePath = join(dir, 'fresh.md')
  await writeFile(filePath, '# Fresh\n\nbody text\n', 'utf8')

  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'versions-deep-fresh-md',
    openFile: filePath,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://markdown/')
    await page.locator('.doc-editor').click()
    await page.waitForTimeout(2000)
    const chrome = await shellChrome(launched.app)
    await chrome.locator('.tab-versions-btn').click()
    const drawer = chrome.locator('.sv-drawer')
    await expect(drawer).toBeVisible({ timeout: 20_000 })
    // no commits exist yet
    expect(
      await listVersions({ userDataDir: launched.userDataDir, docPath: filePath }),
    ).toHaveLength(0)
    await expect(drawer.locator('.sv-changes-indicator')).toBeHidden({ timeout: 6_000 })

    // type without saving: the panel must react at once, against the EMPTY
    // baseline (not "wait for the first commit")
    await page.locator('.doc-editor').click()
    await page.keyboard.press('Control+End')
    await page.keyboard.type(' FRESH-EDIT', { delay: 15 })
    await expect
      .poll(async () => drawer.locator('.sv-changes-indicator').count(), { timeout: 5_000 })
      .toBeGreaterThanOrEqual(1)
    await expect
      .poll(async () => (await drawer.locator('.sv-changes-stat-add').allInnerTexts()).join(' '), {
        timeout: 5_000,
      })
      .toMatch(/\+\d+/)
    await expect(drawer.locator('.sv-changes-stat-add').first()).toContainText('+3')

    await drawer.locator('.sv-changes-stat-add').first().click()
    const modal = drawer.locator('.sv-overlay .sv-modal')
    await expect(modal).toBeVisible({ timeout: 10_000 })
    await expect(modal).toContainText('FRESH-EDIT', { timeout: 10_000 })
    // full DiffViewer toolbar is there (old docs pane parity)
    await expect(modal.locator('.sv-diff-mode-btn')).toHaveCount(2)
    await expect(modal.locator('.sv-diff-stats .sv-diff-stat-add')).toContainText('+3')
    await modal.locator('.sv-close-btn').click()
    await expect(modal).toBeHidden({ timeout: 10_000 })

    // still no commit happened
    expect(
      await listVersions({ userDataDir: launched.userDataDir, docPath: filePath }),
    ).toHaveLength(0)
    // the first named commit captures the live buffer
    await drawer.locator('.sv-commit-input').fill('first-ever')
    await drawer.locator('.sv-commit-btn').click()
    await expect(drawer.locator('.sv-message', { hasText: 'first-ever' })).toBeVisible({
      timeout: 20_000,
    })
    const versions = await listVersions({ userDataDir: launched.userDataDir, docPath: filePath })
    expect(versions.length).toBeGreaterThanOrEqual(1)
    const bytes = await readVersion({
      userDataDir: launched.userDataDir,
      docPath: filePath,
      oid: versions[0]!.oid,
    })
    expect(Buffer.from(bytes!).toString('utf8')).toContain('FRESH-EDIT')
  } finally {
    await closeAndSaveVideo(launched, 'versions-deep-fresh-md')
  }
})

test('undo back to the committed text reads clean and disables Commit (old pane bufferAtClean)', async () => {
  test.setTimeout(240_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-deep-undo-'))
  const filePath = join(dir, 'undo.md')
  await writeFile(filePath, '# Undo\n\nsaved line\n', 'utf8')
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'versions-deep-undo',
    openFile: filePath,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://markdown/')
    await page.locator('.doc-editor').click()
    await page.keyboard.press('Control+End')
    await page.keyboard.type(' SAVED-EDIT', { delay: 15 })
    await page.keyboard.press('Control+s')
    await page.waitForTimeout(1200)
    const chrome = await shellChrome(launched.app)
    await chrome.locator('.tab-versions-btn').click()
    const drawer = chrome.locator('.sv-drawer')
    await expect(drawer).toBeVisible({ timeout: 20_000 })
    await expect
      .poll(async () => drawer.locator('.sv-node').count(), { timeout: 20_000 })
      .toBeGreaterThanOrEqual(1)
    await expect(drawer.locator('.sv-changes-indicator')).toBeHidden({ timeout: 8_000 })

    // edit (dirty), then undo back to the committed text
    await page.locator('.doc-editor').click()
    await page.keyboard.press('Control+End')
    await page.keyboard.type(' TEMP', { delay: 15 })
    await expect
      .poll(async () => drawer.locator('.sv-changes-indicator').count(), { timeout: 6_000 })
      .toBeGreaterThanOrEqual(1)
    await page.keyboard.press('Control+z')
    await expect(drawer.locator('.sv-changes-indicator')).toBeHidden({ timeout: 8_000 })
    await expect(drawer.locator('.sv-commit-btn')).toBeDisabled()
  } finally {
    await closeAndSaveVideo(launched, 'versions-deep-undo')
  }
})

test('new document with NO history: edits, stats and diff work before the first commit (sheets)', async () => {
  test.setTimeout(240_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-deep-sheets-'))
  const filePath = join(dir, 'fresh.xlsx')
  await writeFile(filePath, Buffer.from(await blankXlsxBuffer()))

  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'versions-deep-fresh-sheets',
    openFile: filePath,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://sheets/')
    await page.waitForTimeout(2500)
    const chrome = await shellChrome(launched.app)
    await chrome.locator('.tab-versions-btn').click()
    const drawer = chrome.locator('.sv-drawer')
    await expect(drawer).toBeVisible({ timeout: 20_000 })
    expect(
      await listVersions({ userDataDir: launched.userDataDir, docPath: filePath }),
    ).toHaveLength(0)
    await expect(drawer.locator('.sv-changes-indicator')).toBeHidden({ timeout: 6_000 })

    // type into an unsaved cell: stats/diff must compare against empty HEAD
    const grid = await page.evaluate(() => {
      for (const canvas of document.querySelectorAll('canvas')) {
        const rect = canvas.getBoundingClientRect()
        if (rect.width > 500 && rect.height > 300) return { x: rect.x, y: rect.y }
      }
      return null
    })
    if (!grid) throw new Error('worksheet canvas not found')
    await page.mouse.click(grid.x + 46 + 43, grid.y + 24 + 12)
    await page.keyboard.type('FreshCell', { delay: 30 })
    await page.keyboard.press('Enter')
    await expect
      .poll(async () => drawer.locator('.sv-changes-indicator').count(), { timeout: 6_000 })
      .toBeGreaterThanOrEqual(1)
    await expect
      .poll(
        async () =>
          drawer
            .locator('.sv-changes-stat-add, .sv-changes-stat-del, .sv-changes-stat-diff')
            .count(),
        { timeout: 6_000 },
      )
      .toBeGreaterThanOrEqual(1)
    await drawer
      .locator('.sv-changes-stat-add, .sv-changes-stat-del, .sv-changes-stat-diff')
      .first()
      .click()
    const modal = drawer.locator('.sv-overlay .sv-modal')
    await expect(modal).toBeVisible({ timeout: 10_000 })
    await expect(modal).toContainText('FreshCell', { timeout: 15_000 })
    await modal.locator('.sv-close-btn').click()
    await expect(modal).toBeHidden({ timeout: 10_000 })

    // first commit flushes the sheet buffer and stores the cell
    await drawer.locator('.sv-commit-input').fill('first-sheet')
    await drawer.locator('.sv-commit-btn').click()
    await expect(drawer.locator('.sv-message', { hasText: 'first-sheet' })).toBeVisible({
      timeout: 30_000,
    })
    const versions = await listVersions({ userDataDir: launched.userDataDir, docPath: filePath })
    const bytes = await readVersion({
      userDataDir: launched.userDataDir,
      docPath: filePath,
      oid: versions[0]!.oid,
    })
    const zip = await JSZip.loadAsync(Buffer.from(bytes!))
    const parts: string[] = []
    for (const f of zip.file(/.+/) ?? []) {
      if (/sharedStrings\.xml$|worksheets\/[^/]+\.xml$/i.test(f.name)) {
        parts.push((await f.async('string')).replace(/<[^>]+>/g, ' '))
      }
    }
    expect(parts.join(' ')).toContain('FreshCell')
  } finally {
    await closeAndSaveVideo(launched, 'versions-deep-fresh-sheets')
  }
})

test('diff modal keeps full DiffViewer features (split, checkpoints, swap, search) on docx', async () => {
  test.setTimeout(300_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-deep-diff-'))
  const docPath = join(dir, 'styles.docx')
  await writeFile(docPath, await oneLineDocx('Base quarterly report'))

  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'versions-deep-diff-ui',
    openFile: docPath,
  })
  try {
    const app = launched.app
    await app
      .evaluate(({ dialog }) => {
        dialog.showMessageBox = (async () => ({
          response: 3,
          checkboxChecked: false,
        })) as typeof dialog.showMessageBox
      })
      .catch(() => {})
    const page = await waitForPageWithUrl(app, '://docs/')
    await expect(page.locator('.doc-page p').first()).toContainText('Base quarterly report', {
      timeout: 30_000,
    })
    // second version with different text
    await page.locator('.doc-page p').first().click()
    await page.keyboard.press('End')
    await page.keyboard.type(' EXTRA-LINE', { delay: 15 })
    await docsCommand(app, 'save')
    await expect(page.locator('.doc-page p').first()).toContainText('EXTRA-LINE', {
      timeout: 15_000,
    })

    const chrome = await shellChrome(app)
    await chrome.locator('.tab-versions-btn').click()
    const drawer = chrome.locator('.sv-drawer')
    await expect(drawer).toBeVisible({ timeout: 20_000 })
    await expect
      .poll(async () => drawer.locator('.sv-node').count(), { timeout: 30_000 })
      .toBeGreaterThanOrEqual(2)
    // absolute stamp is the primary time counter (2026-12-25 user report);
    // the relative one stays as auxiliary info next to it
    await expect(drawer.locator('.sv-time').first()).toContainText(/\d{2}[./]\d{2}/)
    await expect(drawer.locator('.sv-time-rel').first()).toBeVisible()

    // editor WebContentsViews paint above shell DOM: opening the diff modal
    // must hide the active view so the modal is visible instead of only the
    // dimmed drawer (user screenshot bug)
    const docsViewVisible = async (): Promise<boolean | null> => {
      return await app.evaluate(({ BrowserWindow }) => {
        const win = BrowserWindow.getAllWindows()[0]
        if (!win) return null
        for (const child of win.contentView.children as Array<{
          webContents?: { getURL?: () => string }
          getVisible?: () => boolean
        }>) {
          const url = child.webContents?.getURL?.() ?? ''
          if (url.includes('://docs/') && typeof child.getVisible === 'function') {
            return child.getVisible()
          }
        }
        return null
      })
    }
    expect(await docsViewVisible()).toBe(true)

    // click newest then oldest → diff modal with full toolbar
    await drawer.locator('.sv-node').nth(0).locator('.sv-line').click()
    await drawer.locator('.sv-node').last().locator('.sv-line').click()
    const modal = drawer.locator('.sv-overlay .sv-modal').first()
    await expect(modal).toBeVisible({ timeout: 20_000 })
    await expect.poll(docsViewVisible, { timeout: 5_000 }).toBe(false)
    await expect(modal.locator('.sv-diff-toolbar')).toBeVisible()
    await expect(modal.locator('.sv-diff-mode-btn')).toHaveCount(2)
    await expect(modal).toContainText('EXTRA-LINE', { timeout: 20_000 })
    await expect(modal.locator('.sv-diff-stats .sv-diff-stat-add')).toContainText('+')
    await expect(modal.locator('.sv-hunk').first()).toBeVisible()

    // split mode reveals checkpoint selectors + swap
    await modal.locator('.sv-diff-mode-btn').nth(1).click()
    await expect(modal.locator('.sv-diff-checkpoint-select')).toHaveCount(2)
    await expect(modal.locator('.sv-diff-split-labels')).toBeVisible()
    // naming sync (2026-12-25 user report): the diff UI names versions the
    // same way the timeline does — localized source + commit message; raw
    // `manual`/`commit` strings must not leak, and the modal title carries
    // the version names instead of a bare oid pair
    await expect(modal.locator('.sv-modal-head')).toContainText('Save')
    await expect(modal.locator('.sv-modal-head')).toContainText('On open')
    const optionText = (
      await modal.locator('.sv-diff-checkpoint-select').first().locator('option').allTextContents()
    ).join('\n')
    expect(optionText).toContain('Save')
    expect(optionText).toContain('On open')
    expect(optionText).not.toContain(' · manual · ')
    expect(optionText).not.toContain(' · commit · ')
    const splitText = await modal.locator('.sv-diff-split-labels').innerText()
    expect(splitText).toContain('Save')
    expect(splitText).not.toContain('manual')
    await expect(modal.locator('.sv-diff-split-row').first()).toBeVisible()
    const fromBefore = await modal.locator('.sv-diff-checkpoint-select').nth(0).inputValue()
    await modal.locator('.sv-diff-swap-btn').click()
    await expect
      .poll(async () => modal.locator('.sv-diff-checkpoint-select').nth(0).inputValue(), {
        timeout: 10_000,
      })
      .not.toBe(fromBefore)

    // in-diff search highlights matches and reports a count
    await modal.locator('.sv-diff-search-toggle').click()
    const search = modal.locator('.sv-diff-search-input')
    await expect(search).toBeVisible()
    await search.fill('EXTRA-LINE')
    await expect(modal.locator('.sv-diff-search-count')).toContainText('/')
    await expect(modal.locator('.sv-diff-search-hit').first()).toBeVisible()

    // closing the modal clears the checkpoint selection (old pane parity)
    await modal.locator('.sv-close-btn').click()
    await expect(modal).toBeHidden({ timeout: 10_000 })
    await expect.poll(docsViewVisible, { timeout: 5_000 }).toBe(true)
    await expect(drawer.locator('.sv-from-badge')).toHaveCount(0)
    // a fresh click selects "from" again rather than opening a stale diff
    await drawer.locator('.sv-node').nth(0).locator('.sv-line').click()
    await expect(drawer.locator('.sv-node-selected')).toHaveCount(1)
  } finally {
    await closeAndSaveVideo(launched, 'versions-deep-diff-ui')
  }
})

test('formatting-only docx edit flips CHANGES and commits (content vs identical text)', async () => {
  test.setTimeout(240_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-deep-fmt-'))
  const docPath = join(dir, 'format.docx')
  await writeFile(docPath, await oneLineDocx('Format only text'))

  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'versions-deep-format',
    openFile: docPath,
  })
  try {
    const app = launched.app
    await app
      .evaluate(({ dialog }) => {
        dialog.showMessageBox = (async () => ({
          response: 3,
          checkboxChecked: false,
        })) as typeof dialog.showMessageBox
      })
      .catch(() => {})
    const page = await waitForPageWithUrl(app, '://docs/')
    await expect(page.locator('.doc-page p').first()).toContainText('Format only text', {
      timeout: 30_000,
    })
    const chrome = await shellChrome(app)
    await chrome.locator('.tab-versions-btn').click()
    const drawer = chrome.locator('.sv-drawer')
    await expect(drawer).toBeVisible({ timeout: 20_000 })
    await expect(drawer.locator('.sv-changes-indicator')).toBeHidden({ timeout: 8_000 })
    await page.waitForTimeout(1000)

    // select all of the document's text and toggle bold: no text changes
    // at all (whole-doc selection is deterministic regardless of caret)
    const p = page.locator('.doc-page p').first()
    await p.click()
    await page.keyboard.press('Control+a')
    await page.keyboard.press('Control+b')
    await page.waitForTimeout(500)
    await expect
      .poll(async () => drawer.locator('.sv-changes-indicator').count(), { timeout: 6_000 })
      .toBeGreaterThanOrEqual(1)
    // text diff is zero; the changes line falls back to Diff
    await expect(
      drawer.locator('.sv-changes-stat-diff, .sv-changes-stat-add, .sv-changes-stat-del').first(),
    ).toBeVisible({ timeout: 10_000 })
    await drawer
      .locator('.sv-changes-stat-diff, .sv-changes-stat-add, .sv-changes-stat-del')
      .first()
      .click()
    const modal = drawer.locator('.sv-overlay .sv-modal')
    await expect(modal).toBeVisible({ timeout: 10_000 })
    await expect(modal).toContainText('Content differs', { timeout: 10_000 })

    // commit it: the version must land (ZIP entry signature saw the change)
    await modal.locator('.sv-close-btn').click()
    await expect(modal).toBeHidden({ timeout: 10_000 })
    const before = await listVersions({ userDataDir: launched.userDataDir, docPath })
    await drawer.locator('.sv-commit-input').fill('bold-only')
    await drawer.locator('.sv-commit-btn').click()
    await expect(drawer.locator('.sv-message', { hasText: 'bold-only' })).toBeVisible({
      timeout: 20_000,
    })
    const after = await listVersions({ userDataDir: launched.userDataDir, docPath })
    expect(after.length).toBeGreaterThan(before.length)
    const bytes = await readVersion({
      userDataDir: launched.userDataDir,
      docPath,
      oid: after[0]!.oid,
    })
    const zip = await JSZip.loadAsync(Buffer.from(bytes!))
    const xml = await zip.file('word/document.xml')!.async('string')
    // formatting landed: a bold run/paragraph property is present in the commit
    expect(xml).toMatch(/<w:b\b/)
    expect(xml.replace(/<[^>]+>/g, '')).toContain('Format only text')
    // save so disk matches the commit while closing
    await docsCommand(app, 'save')
    await page.waitForTimeout(1000)
  } finally {
    await closeAndSaveVideo(launched, 'versions-deep-format')
  }
})

const RESTORE_KINDS = [
  { kind: 'html', url: '://html/', file: 'page.html' },
  { kind: 'whiteboard', url: '://whiteboard/', file: 'plan.whiteboard' },
  { kind: 'slides', url: '://slides/', file: 'deck.pptx' },
  { kind: 'pdf', url: '://pdf/', file: 'doc.pdf' },
] as const

for (const r of RESTORE_KINDS) {
  test(`restore round-trip replaces disk and reloads the tab: ${r.kind}`, async () => {
    test.setTimeout(240_000)
    const dir = await mkdtemp(join(tmpdir(), `genoffice-deep-restore-${r.kind}-`))
    const filePath = join(dir, r.file)
    const fixture =
      r.kind === 'html'
        ? Buffer.from('<p>restore html base</p>\n', 'utf8')
        : r.kind === 'whiteboard'
          ? Buffer.from(JSON.stringify(blankBoard('restore', randomUUID)), 'utf8')
          : r.kind === 'slides'
            ? Buffer.alloc(0)
            : Buffer.from(
                await (async () => {
                  const { blankPdfBuffer } = await import('../apps/pdf/src/main/blank-pdf')
                  return await blankPdfBuffer()
                })(),
              )
    await writeFile(filePath, fixture)

    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: `versions-deep-restore-${r.kind}`,
      openFile: filePath,
    })
    try {
      const page = await waitForPageWithUrl(launched.app, r.url)
      await page.waitForTimeout(2500)
      const chrome = await shellChrome(launched.app)
      await chrome.locator('.tab-versions-btn').click()
      const drawer = chrome.locator('.sv-drawer')
      await expect(drawer).toBeVisible({ timeout: 20_000 })

      // v1 = original fixture
      await drawer.locator('.sv-commit-input').fill('v1-original')
      await drawer.locator('.sv-commit-btn').click()
      await expect(drawer.locator('.sv-message', { hasText: 'v1-original' })).toBeVisible({
        timeout: 20_000,
      })
      // v2 = fixture + external marker bytes
      const marker = Buffer.from(` EXT-${r.kind}`, 'utf8')
      await writeFile(filePath, Buffer.concat([fixture, marker]))
      await expect
        .poll(async () => drawer.locator('.sv-changes-indicator').count(), { timeout: 8_000 })
        .toBeGreaterThanOrEqual(1)
      await drawer.locator('.sv-commit-input').fill('v2-changed')
      await drawer.locator('.sv-commit-btn').click()
      await expect(drawer.locator('.sv-message', { hasText: 'v2-changed' })).toBeVisible({
        timeout: 20_000,
      })
      await expect
        .poll(async () => drawer.locator('.sv-node').count(), { timeout: 20_000 })
        .toBeGreaterThanOrEqual(2)

      // restore v1 (the oldest node)
      await drawer
        .locator('.sv-node', { hasText: 'v1-original' })
        .locator('.sv-restore-btn')
        .click()
      await expect(drawer.locator('.sv-confirm')).toBeVisible({ timeout: 10_000 })
      await drawer.locator('.sv-confirm .sv-restore-btn').click()

      // disk is back to the exact original bytes, tab reloaded, panel follows
      await expect
        .poll(
          async () => {
            const disk = await readFile(filePath)
            return disk.equals(fixture)
          },
          { timeout: 25_000, message: 'restored disk bytes match v1' },
        )
        .toBe(true)
      await expect(drawer).toBeVisible({ timeout: 10_000 })
      await expect(drawer.locator('.sv-path')).toContainText(r.file)
      // the restored disk differs from HEAD (v2) → CHANGES flips on its own
      await expect
        .poll(async () => drawer.locator('.sv-changes-indicator').count(), { timeout: 8_000 })
        .toBeGreaterThanOrEqual(1)
      // the owning tab was reopened on the restored bytes
      await expect
        .poll(async () => {
          for (const w of launched.app.windows()) {
            const href = await w.evaluate(() => window.location.href).catch(() => '')
            if (href.includes(r.url)) return true
          }
          return false
        })
        .toBe(true)
    } finally {
      await closeAndSaveVideo(launched, `versions-deep-restore-${r.kind}`)
    }
  })
}

test('every app entry opens the same drawer across formats (cross-format session)', async () => {
  test.setTimeout(360_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-deep-cross-'))
  const fixtures: Array<{
    kind: string
    file: string
    url: string
    bytes: Buffer
    toggle: (page: Page, path: string) => Promise<void>
  }> = [
    {
      kind: 'markdown',
      file: 'note.md',
      url: '://markdown/',
      bytes: Buffer.from('# Cross\n\nmd\n', 'utf8'),
      toggle: async (page, path) => {
        await page.evaluate((p) => {
          const api = (
            window as unknown as {
              markdownApi: { versionsToggle: (p: string) => Promise<unknown> }
            }
          ).markdownApi
          return api.versionsToggle(p)
        }, path)
      },
    },
    {
      kind: 'html',
      file: 'page.html',
      url: '://html/',
      bytes: Buffer.from('<p>html</p>\n', 'utf8'),
      toggle: async (page) => {
        await page.evaluate(() => {
          const api = (window as unknown as { htmlApi: { versionsToggle: () => Promise<unknown> } })
            .htmlApi
          return api.versionsToggle()
        })
      },
    },
    {
      kind: 'sheets',
      file: 'book.xlsx',
      url: '://sheets/',
      bytes: Buffer.from(await blankXlsxBuffer()),
      toggle: async (page) => {
        await page.evaluate(() => {
          const api = (
            window as unknown as { desktopApi: { versionsToggle: () => Promise<unknown> } }
          ).desktopApi
          return api.versionsToggle()
        })
      },
    },
    {
      kind: 'docs',
      file: 'report.docx',
      url: '://docs/',
      bytes: await oneLineDocx('Cross format'),
      toggle: async (page, path) => {
        await page.evaluate((p) => {
          const api = (
            window as unknown as { desktop: { versionsToggleFor: (p: string) => Promise<unknown> } }
          ).desktop
          return api.versionsToggleFor(p)
        }, path)
      },
    },
    {
      kind: 'whiteboard',
      file: 'plan.whiteboard',
      url: '://whiteboard/',
      bytes: Buffer.from(JSON.stringify(blankBoard('plan', randomUUID)), 'utf8'),
      toggle: async (page) => {
        await page.evaluate(() => {
          const api = (
            window as unknown as { whiteboard: { versionsToggle: () => Promise<unknown> } }
          ).whiteboard
          return api.versionsToggle()
        })
      },
    },
    {
      kind: 'slides',
      file: 'deck.pptx',
      url: '://slides/',
      bytes: Buffer.alloc(0),
      toggle: async (page) => {
        await page.evaluate(() => {
          const api = (
            window as unknown as { slidesApi: { versionsToggle: () => Promise<unknown> } }
          ).slidesApi
          return api.versionsToggle()
        })
      },
    },
    {
      kind: 'pdf',
      file: 'doc.pdf',
      url: '://pdf/',
      bytes: Buffer.from(
        await (async () => {
          const { blankPdfBuffer } = await import('../apps/pdf/src/main/blank-pdf')
          return await blankPdfBuffer()
        })(),
      ),
      toggle: async (page) => {
        await page.evaluate(() => {
          const api = (window as unknown as { pdfApi: { versionsToggle: () => Promise<unknown> } })
            .pdfApi
          return api.versionsToggle()
        })
      },
    },
  ]
  for (const f of fixtures) await writeFile(join(dir, f.file), f.bytes)

  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'versions-deep-cross',
    openFile: join(dir, fixtures[0]!.file),
  })
  try {
    const { app } = launched
    const pages: Page[] = []
    pages.push(await waitForPageWithUrl(app, fixtures[0]!.url))
    const chrome = await shellChrome(app)
    const drawer = chrome.locator('.sv-drawer')

    for (let i = 1; i < fixtures.length; i++) {
      const f = fixtures[i]!
      const path = join(dir, f.file)
      // close the drawer first so each entry is proven to open it
      if (await drawer.isVisible().catch(() => false)) {
        await drawer.locator('.sv-head .sv-close-btn').click()
        await expect(drawer).toBeHidden({ timeout: 10_000 })
      }
      await chrome.evaluate(
        (p) =>
          (
            window as unknown as { aiOffice: { openPath: (p: string) => Promise<void> } }
          ).aiOffice.openPath(p),
        path,
      )
      // wait until a new page of this format exists and is ready
      const deadline = Date.now() + 30_000
      let page: Page | null = null
      while (Date.now() < deadline && !page) {
        for (const w of app.windows()) {
          if (pages.includes(w)) continue
          const href = await w.evaluate(() => window.location.href).catch(() => '')
          if (href.includes(f.url)) {
            page = w
            break
          }
        }
        if (!page) await app.waitForEvent('window', { timeout: 500 }).catch(() => {})
      }
      expect(page, `page for ${f.kind}`).toBeTruthy()
      pages.push(page!)
      await page!.waitForTimeout(2500)
      await f.toggle(page!, path)
      await expect(drawer).toBeVisible({ timeout: 20_000 })
      await expect(drawer.locator('.sv-path')).toContainText(f.file, { timeout: 10_000 })
      await expect(drawer.locator('.sv-section').first()).toBeVisible({ timeout: 10_000 })
    }
  } finally {
    await closeAndSaveVideo(launched, 'versions-deep-cross')
  }
})

test('Save As moves the drawer to the new document and starts its own history', async () => {
  test.setTimeout(240_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-deep-saveas-'))
  const srcPath = join(dir, 'source.md')
  const copyPath = join(dir, 'saved-copy.md')
  await writeFile(srcPath, '# Source\n\nsource body\n', 'utf8')

  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'versions-deep-saveas',
    openFile: srcPath,
  })
  try {
    const { app } = launched
    const page = await waitForPageWithUrl(app, '://markdown/')
    await page.locator('.doc-editor').click()
    await page.keyboard.press('Control+End')
    await page.keyboard.type(' SOURCE-EDIT', { delay: 15 })
    await page.keyboard.press('Control+s')
    await page.waitForTimeout(1200)
    const chrome = await shellChrome(app)
    await chrome.locator('.tab-versions-btn').click()
    const drawer = chrome.locator('.sv-drawer')
    await expect(drawer).toBeVisible({ timeout: 20_000 })
    await expect(drawer.locator('.sv-path')).toContainText('source.md')
    await expect
      .poll(async () => drawer.locator('.sv-node').count(), { timeout: 20_000 })
      .toBeGreaterThanOrEqual(1)

    // Save As to a new path (dialog answered from the main process)
    await app.evaluate(({ dialog }, out) => {
      dialog.showSaveDialog = (async () => ({
        canceled: false,
        filePath: out,
      })) as typeof dialog.showSaveDialog
    }, copyPath)
    await page.locator('.doc-editor').click()
    await page.keyboard.press('Control+Shift+S')

    await expect
      .poll(
        async () => {
          try {
            return (await readFile(copyPath, 'utf8')).includes('SOURCE-EDIT')
          } catch {
            return false
          }
        },
        { timeout: 20_000, message: 'Save As wrote the copy' },
      )
      .toBe(true)
    // the drawer follows the tab to the new document
    await expect(drawer.locator('.sv-path')).toContainText('saved-copy.md', { timeout: 15_000 })
    // the new path gets its own history carrying the saved content
    await expect
      .poll(
        async () => {
          const vs = await listVersions({ userDataDir: launched.userDataDir, docPath: copyPath })
          if (vs.length === 0) return false
          const b = await readVersion({
            userDataDir: launched.userDataDir,
            docPath: copyPath,
            oid: vs[0]!.oid,
          })
          return !!b && Buffer.from(b).toString('utf8').includes('SOURCE-EDIT')
        },
        { timeout: 20_000, message: 'copy history committed' },
      )
      .toBe(true)
    await expect
      .poll(async () => drawer.locator('.sv-node').count(), { timeout: 15_000 })
      .toBeGreaterThanOrEqual(1)
    // the original path's history is untouched (still exists separately)
    const srcVersions = await listVersions({
      userDataDir: launched.userDataDir,
      docPath: srcPath,
    })
    expect(srcVersions.length).toBeGreaterThanOrEqual(1)
  } finally {
    await closeAndSaveVideo(launched, 'versions-deep-saveas')
  }
})

test('drawer follows tab switches and newly opened documents', async () => {
  test.setTimeout(300_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-deep-tabs-'))
  const aPath = join(dir, 'alpha.md')
  const bPath = join(dir, 'beta.md')
  await writeFile(aPath, '# Alpha\n\nalpha body\n', 'utf8')
  await writeFile(bPath, '# Beta\n\nbeta body\n', 'utf8')

  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'versions-deep-tabs',
    openFile: aPath,
  })
  try {
    const app = launched.app
    const pageA = await waitForPageWithUrl(app, '://markdown/')
    await pageA.locator('.doc-editor').click()
    await pageA.keyboard.press('Control+End')
    await pageA.keyboard.type(' ALPHA-EDIT', { delay: 15 })
    await pageA.keyboard.press('Control+s')
    await pageA.waitForTimeout(1200)

    const chrome = await shellChrome(app)
    await chrome.locator('.tab-versions-btn').click()
    const drawer = chrome.locator('.sv-drawer')
    await expect(drawer).toBeVisible({ timeout: 20_000 })
    await expect(drawer.locator('.sv-path')).toContainText('alpha.md')
    await expect
      .poll(async () => drawer.locator('.sv-node').count(), { timeout: 20_000 })
      .toBeGreaterThanOrEqual(1)

    // open a second document: it becomes the active tab and the drawer follows
    await chrome.evaluate(
      (p) =>
        (
          window as unknown as { aiOffice: { openPath: (p: string) => Promise<void> } }
        ).aiOffice.openPath(p),
      bPath,
    )
    const pageB = await waitForNewPageWithUrl(app, '://markdown/', [pageA])
    await expect(drawer.locator('.sv-path')).toContainText('beta.md', { timeout: 15_000 })
    await pageB.locator('.doc-editor').waitFor({ timeout: 20_000 })
    await pageB.waitForTimeout(800)
    // beta has no versions yet
    await expect.poll(async () => drawer.locator('.sv-node').count(), { timeout: 10_000 }).toBe(0)
    // edit + save beta: its own history appears, alpha's does not leak in
    await pageB.locator('.doc-editor').click()
    await pageB.keyboard.press('Control+End')
    await pageB.keyboard.type(' BETA-EDIT', { delay: 15 })
    await pageB.keyboard.press('Control+s')
    await expect
      .poll(async () => drawer.locator('.sv-node').count(), { timeout: 20_000 })
      .toBeGreaterThanOrEqual(1)
    const betaVersions = await listVersions({
      userDataDir: launched.userDataDir,
      docPath: bPath,
    })
    expect(betaVersions.length).toBeGreaterThanOrEqual(1)
    expect(
      Buffer.from(
        (await readVersion({
          userDataDir: launched.userDataDir,
          docPath: bPath,
          oid: betaVersions[0]!.oid,
        }))!,
      ).toString('utf8'),
    ).toContain('BETA-EDIT')

    // switch back to alpha: the drawer repaints with alpha's history
    const tabs = await chrome.evaluate(() =>
      (
        window as unknown as {
          aiOfficeTabs: {
            list: () => Promise<
              Array<{ id: string; title: string; active: boolean; filePath?: string }>
            >
          }
        }
      ).aiOfficeTabs.list(),
    )
    const alphaTab = tabs.find(
      (t) => (t.filePath ?? '').includes('alpha.md') || t.title.includes('alpha'),
    )
    expect(alphaTab).toBeTruthy()
    await chrome.evaluate(
      (id) =>
        (
          window as unknown as { aiOfficeTabs: { activate: (id: string) => Promise<void> } }
        ).aiOfficeTabs.activate(id),
      alphaTab!.id,
    )
    await expect(drawer.locator('.sv-path')).toContainText('alpha.md', { timeout: 15_000 })
    await expect
      .poll(async () => drawer.locator('.sv-node').count(), { timeout: 15_000 })
      .toBeGreaterThanOrEqual(1)
    // the visible version is alpha's (message from its named save is present)
    const alphaVersions = await listVersions({
      userDataDir: launched.userDataDir,
      docPath: aPath,
    })
    expect(
      Buffer.from(
        (await readVersion({
          userDataDir: launched.userDataDir,
          docPath: aPath,
          oid: alphaVersions[0]!.oid,
        }))!,
      ).toString('utf8'),
    ).toContain('ALPHA-EDIT')

    // clicking the alpha tab again after closing drawer: drawer state follows
    await drawer.locator('.sv-close-btn').first().click()
    await expect(drawer).toBeHidden({ timeout: 10_000 })
    await chrome.locator('.tab-versions-btn').click()
    await expect(drawer).toBeVisible({ timeout: 15_000 })
    await expect(drawer.locator('.sv-path')).toContainText('alpha.md')
  } finally {
    await closeAndSaveVideo(launched, 'versions-deep-tabs')
  }
})
