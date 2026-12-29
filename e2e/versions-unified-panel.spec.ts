import { test, expect, type ElectronApplication, type Page } from '@playwright/test'
import { mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import { randomUUID } from 'node:crypto'
import { blankXlsxBuffer } from '@genoffice/xlsx-gateway/gateway/csv-import-xlsx'
import { listVersions, readVersion } from '@genoffice/doc-versioning'
import { blankBoard } from '../apps/whiteboard/src/shared/board'
import { blankPdfBuffer } from '../apps/pdf/src/main/blank-pdf'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl, type LaunchedApp } from './helpers'

/**
 * The ONE versions panel (2026-12-24 unification) under the user's bug
 * reports, now asserting CONTENT and live-buffer reactivity, not just that a
 * node appears:
 *  - the drawer repaints on its own (no click, no tab switch) within ~1s;
 *  - every format's unsaved editor buffer shows "Unsaved changes in editor"
 *    and a panel Commit captures that buffer;
 *  - external working-tree edits flip CHANGES, +N/−N works and opens the HEAD
 *    diff containing the change;
 *  - named iterative commits land and their stored bytes really carry the
 *    edit (verified by reading the git-backed store, not just the list);
 *  - version-vs-version diff includes the changed marker;
 *  - restore round-trip restores the oldest save and leaves the panel dirty;
 *  - rollback to an intermediate version + continue working from it (docs,
 *    sheets) verified in the store.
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

async function docsCommand(app: ElectronApplication, command: string): Promise<void> {
  await app.evaluate(({ webContents }, cmd) => {
    webContents
      .getAllWebContents()
      .find((w) => w.getURL().includes('://docs/'))
      ?.send('menu:command', cmd)
  }, command)
}

/** text-visible content of stored bytes, per container (standalone e2e
 *  helper: importing @genoffice/doc-diff from the test runner pulls the
 *  ESM-only file-parse module into Playwright's CJS loader) */
async function storedText(kind: Kind, bytes: Uint8Array): Promise<string | null> {
  const buf = Buffer.from(bytes)
  if (kind === 'markdown' || kind === 'html' || kind === 'whiteboard') {
    return buf.toString('utf8')
  }
  if (kind === 'docs') {
    const zip = await JSZip.loadAsync(buf)
    const xml = await zip.file('word/document.xml')?.async('string')
    return xml ? xml.replace(/<[^>]+>/g, '') : null
  }
  if (kind === 'sheets') {
    const zip = await JSZip.loadAsync(buf)
    const parts: string[] = []
    for (const f of zip.file(/.+/) ?? []) {
      if (/sharedStrings\.xml$|worksheets\/[^/]+\.xml$/i.test(f.name)) {
        parts.push((await f.async('string')).replace(/<[^>]+>/g, ' '))
      }
    }
    return parts.join(' ')
  }
  return null
}

/** newest stored version of a document: its commit message + extracted text + raw bytes */
async function newestStored(
  launched: LaunchedApp,
  filePath: string,
  kind: Kind,
): Promise<{ message: string; oid: string; text: string | null; raw: string } | null> {
  const versions = await listVersions({ userDataDir: launched.userDataDir, docPath: filePath })
  const head = versions[0]
  if (!head) return null
  const bytes = await readVersion({
    userDataDir: launched.userDataDir,
    docPath: filePath,
    oid: head.oid,
  })
  if (!bytes) return null
  const text = await storedText(kind, bytes)
  return {
    message: head.message,
    oid: head.oid,
    text,
    raw: Buffer.from(bytes).toString('latin1'),
  }
}

/** wait until the drawer's version list stops changing (no fetch in flight) */
async function waitListStable(drawer: import('@playwright/test').Locator): Promise<number> {
  let last = -1
  for (let i = 0; i < 20; i++) {
    const loading = await drawer.locator('.sv-empty', { hasText: 'Loading' }).count()
    const count = await drawer.locator('.sv-node').count()
    if (loading === 0 && count === last) return count
    last = count
    await drawer.page().waitForTimeout(300)
  }
  return last
}

type Kind = 'markdown' | 'html' | 'sheets' | 'docs' | 'whiteboard' | 'slides' | 'pdf'

interface Case {
  kind: Kind
  url: string
  file: string
  fixture: () => Promise<Buffer>
  /** editor interaction that produces a save-worthy change; null = the type
   *  has no cheap UI edit, its history starts with the first panel commit */
  edit: ((page: Page, app: ElectronApplication) => Promise<void>) | null
  /** unsaved edit that must flip the panel dirty and be captured by a panel
   *  Commit (the live-buffer path) */
  preCommit?: (page: Page, app: ElectronApplication) => Promise<void>
  /** marker the first stored version must carry after the initial edit */
  initialMarker?: string
  /** marker the named buffer commit must carry */
  bufferMarker?: string
  /** clear the editor dirty state after the buffer commit (save) */
  clearDirty?: (page: Page, app: ElectronApplication) => Promise<void>
  /** extracted text is unreadable for binary containers (the store still
   *  keeps the exact bytes; assertions use raw) */
  textExtract?: boolean
}

/** a text-visible edit of the working tree from outside the app, per container */
async function externalEdit(kind: Kind, filePath: string, n: number): Promise<void> {
  if (kind === 'markdown' || kind === 'html' || kind === 'whiteboard') {
    await writeFile(
      filePath,
      Buffer.concat([await readFile(filePath), Buffer.from(`\n<!-- EXT-${n} -->\n`, 'utf8')]),
    )
    return
  }
  if (kind === 'slides' || kind === 'pdf') {
    // binary containers: appended bytes make the commit land through the byte
    // path (the bytes still belong to the document's history)
    await writeFile(
      filePath,
      Buffer.concat([await readFile(filePath), Buffer.from(` EXT-${n}`, 'utf8')]),
    )
    return
  }
  if (kind === 'docs') {
    const zip = await JSZip.loadAsync(await readFile(filePath))
    const f = zip.file('word/document.xml')!
    const xml = await f.async('string')
    zip.file('word/document.xml', xml.replace('</w:p>', `<w:r><w:t> EXT-${n}</w:t></w:r></w:p>`))
    await writeFile(filePath, await zip.generateAsync({ type: 'nodebuffer' }))
    return
  }
  // xlsx: the sheets edit wrote 'Hello'; rewrite the first inline/shared
  // string so the extractor sees the change
  const zip = await JSZip.loadAsync(await readFile(filePath))
  const entries = zip.file(/.+/) ?? []
  const shared = entries.find((f) => /(^|\/)sharedStrings\.xml$/i.test(f.name))
  if (shared) {
    const xml = await shared.async('string')
    const next = xml.replace(/<t([^>]*)>([^<]*)<\/t>/, (_m, attrs, text) => {
      return `<t${attrs}>${text} EXT-${n}</t>`
    })
    if (next !== xml) {
      zip.file(shared.name, next)
      await writeFile(filePath, await zip.generateAsync({ type: 'nodebuffer' }))
      return
    }
  }
  const sheet = entries.find((f) => /worksheets\/[^/]+\.xml$/i.test(f.name))
  if (sheet) {
    const xml = await sheet.async('string')
    const next = xml.replace(
      /<is><t([^>]*)>([^<]*)<\/t><\/is>/,
      (_m, attrs, text) => `<is><t${attrs}>${text} EXT-${n}</t></is>`,
    )
    if (next !== xml) {
      zip.file(sheet.name, next)
      await writeFile(filePath, await zip.generateAsync({ type: 'nodebuffer' }))
      return
    }
  }
  throw new Error('no editable text cell found in the workbook')
}

const CASES: Case[] = [
  {
    kind: 'markdown',
    url: '://markdown/',
    file: 'note.md',
    fixture: async () => Buffer.from('# Unified\n\nbase text\n', 'utf8'),
    edit: async (page) => {
      await page.locator('.doc-editor').click()
      await page.keyboard.type(' ZZMARK-ONE', { delay: 10 })
      await page.keyboard.press('Control+s')
      await page.waitForTimeout(1500)
      await page.keyboard.type(' ZZMARK-TWO', { delay: 10 })
      await page.keyboard.press('Control+s')
      await page.waitForTimeout(1500)
    },
    initialMarker: 'ZZMARK-TWO',
    preCommit: async (page) => {
      await page.locator('.doc-editor').click()
      await page.keyboard.press('Control+End')
      await page.keyboard.type(' COMMIT-1', { delay: 10 })
    },
    bufferMarker: 'COMMIT-1',
    clearDirty: async (page) => {
      await page.locator('.doc-editor').click()
      await page.keyboard.press('Control+s')
      await page.waitForTimeout(800)
    },
    textExtract: true,
  },
  {
    kind: 'html',
    url: '://html/',
    file: 'page.html',
    fixture: async () => Buffer.from('<p>base</p>\n', 'utf8'),
    edit: async (page) => {
      await page.locator('.rb-view', { hasText: /Source/ }).click()
      const source = page.locator('.source-editor .cm-content')
      await expect(source).toBeVisible({ timeout: 30_000 })
      await source.click()
      await page.keyboard.type('\n<!-- MARK-H -->\n', { delay: 10 })
      await page.keyboard.press('Control+s')
      await page.waitForTimeout(1200)
    },
    initialMarker: 'MARK-H',
    preCommit: async (page) => {
      await page.locator('.source-editor .cm-content').click()
      await page.keyboard.press('Control+End')
      await page.keyboard.type('\n<!-- COMMIT-1 -->', { delay: 10 })
    },
    bufferMarker: 'COMMIT-1',
    clearDirty: async (page) => {
      await page.locator('.source-editor .cm-content').click()
      await page.keyboard.press('Control+s')
      await page.waitForTimeout(800)
    },
    textExtract: true,
  },
  {
    kind: 'sheets',
    url: '://sheets/',
    file: 'book.xlsx',
    fixture: async () => Buffer.from(await blankXlsxBuffer()),
    edit: async (page) => {
      const grid = await page.evaluate(() => {
        for (const canvas of document.querySelectorAll('canvas')) {
          const rect = canvas.getBoundingClientRect()
          if (rect.width > 500 && rect.height > 300) return { x: rect.x, y: rect.y }
        }
        return null
      })
      if (!grid) throw new Error('worksheet canvas not found')
      await page.mouse.click(grid.x + 46 + 43, grid.y + 24 + 12)
      await page.keyboard.type('Hello', { delay: 30 })
      await page.keyboard.press('Enter')
      await page.waitForTimeout(500)
      await page.locator('.qa-btn').first().click()
      await page.waitForTimeout(1500)
    },
    initialMarker: 'Hello',
    preCommit: async (page) => {
      // type into an unsaved cell: the journal is dirty, the disk is not
      const grid = await page.evaluate(() => {
        for (const canvas of document.querySelectorAll('canvas')) {
          const rect = canvas.getBoundingClientRect()
          if (rect.width > 500 && rect.height > 300) return { x: rect.x, y: rect.y }
        }
        return null
      })
      if (!grid) throw new Error('worksheet canvas not found')
      await page.mouse.click(grid.x + 46 + 43, grid.y + 24 + 12 + 20)
      await page.keyboard.type('COMMIT-1', { delay: 30 })
      await page.keyboard.press('Enter')
      await page.waitForTimeout(300)
    },
    bufferMarker: 'COMMIT-1',
    textExtract: true,
  },
  {
    kind: 'docs',
    url: '://docs/',
    file: 'report.docx',
    fixture: oneLineDocx,
    edit: async (page, app) => {
      const paragraph = page.locator('.doc-page p').first()
      await paragraph.click()
      await page.keyboard.press('End')
      await page.keyboard.type(' MARK-DOC', { delay: 10 })
      await docsCommand(app, 'save')
      await page.waitForTimeout(1500)
    },
    initialMarker: 'MARK-DOC',
    preCommit: async (page) => {
      const paragraph = page.locator('.doc-page p').first()
      await paragraph.click()
      await page.keyboard.press('End')
      await page.keyboard.type(' COMMIT-1', { delay: 10 })
    },
    bufferMarker: 'COMMIT-1',
    clearDirty: async (_page, app) => {
      await docsCommand(app, 'save')
      await (await shellChrome(app)).waitForTimeout(1000)
    },
    textExtract: true,
  },
  {
    kind: 'whiteboard',
    url: '://whiteboard/',
    file: 'plan.whiteboard',
    fixture: async () => Buffer.from(JSON.stringify(blankBoard('plan', randomUUID)), 'utf8'),
    edit: null,
    textExtract: true,
  },
  {
    kind: 'slides',
    url: '://slides/',
    file: 'deck.pptx',
    // a 0-byte .pptx is an empty deck, not a corrupt one (slides-main)
    fixture: async () => Buffer.alloc(0),
    edit: null,
    textExtract: false,
  },
  {
    kind: 'pdf',
    url: '://pdf/',
    file: 'doc.pdf',
    fixture: async () => Buffer.from(await blankPdfBuffer()),
    edit: null,
    textExtract: false,
  },
]

const ROLLBACK_KINDS = ['markdown', 'docs', 'sheets'] as const
type RollbackKind = (typeof ROLLBACK_KINDS)[number]

/** wait for a markdown page that is not one of the excluded (old) pages */
async function waitForNewMarkdownPage(
  app: ElectronApplication,
  exclude: Page[],
  timeoutMs = 30_000,
): Promise<Page> {
  const deadline = Date.now() + timeoutMs
  for (;;) {
    for (const candidate of app.windows()) {
      if (exclude.includes(candidate)) continue
      const href = await candidate.evaluate(() => window.location.href).catch(() => '')
      if (href.includes('://markdown/')) return candidate
    }
    const remaining = deadline - Date.now()
    if (remaining <= 0) throw new Error('no new markdown page after restore')
    await app.waitForEvent('window', { timeout: Math.min(remaining, 500) }).catch(() => {})
  }
}

/** edit helper per kind: write a marker and save it as a version */
async function rollbackEdit(
  kind: RollbackKind,
  page: Page,
  app: ElectronApplication,
  mark: string,
): Promise<void> {
  if (kind === 'markdown') {
    await page.locator('.doc-editor').click()
    await page.keyboard.press('Control+End')
    await page.keyboard.type(` MARK-${mark}`, { delay: 15 })
    await page.keyboard.press('Control+s')
    // a blur/autosave can add intermediate commits: the rollback target is
    // selected by its stored content, never by a fragile list index
    await page.waitForTimeout(2500)
    return
  }
  if (kind === 'docs') {
    const paragraph = page.locator('.doc-page p').first()
    await paragraph.click()
    await page.keyboard.press('End')
    await page.keyboard.type(` MARK-${mark}`, { delay: 10 })
    await app.evaluate(({ webContents }, cmd) => {
      webContents
        .getAllWebContents()
        .find((w) => w.getURL().includes('://docs/'))
        ?.send('menu:command', cmd)
    }, 'save')
    await page.waitForTimeout(2500)
    return
  }
  let grid: { x: number; y: number } | null = null
  for (let i = 0; i < 30 && !grid; i++) {
    grid = await page.evaluate(() => {
      for (const canvas of document.querySelectorAll('canvas')) {
        const rect = canvas.getBoundingClientRect()
        if (rect.width > 500 && rect.height > 300) return { x: rect.x, y: rect.y }
      }
      return null
    })
    if (!grid) await page.waitForTimeout(1000)
  }
  if (!grid) throw new Error('worksheet canvas not found')
  await page.mouse.click(grid.x + 46 + 43, grid.y + 24 + 12)
  await page.keyboard.type(`ROLL${mark}`, { delay: 30 })
  await page.keyboard.press('Enter')
  await page.waitForTimeout(500)
  await page.locator('.qa-btn').first().click()
  await page.waitForTimeout(2500)
}

for (const kind of ROLLBACK_KINDS) {
  test(`rollback to an intermediate version and continue from it: ${kind}`, async () => {
    test.setTimeout(300_000)
    const dir = await mkdtemp(join(tmpdir(), `genoffice-rollback-${kind}-`))
    const filePath = join(
      dir,
      kind === 'docs' ? 'report.docx' : kind === 'markdown' ? 'roll.md' : 'book.xlsx',
    )
    const fixture =
      kind === 'docs'
        ? await oneLineDocx()
        : kind === 'markdown'
          ? Buffer.from('# Rollback\n\nbase text\n', 'utf8')
          : Buffer.from(await blankXlsxBuffer())
    await writeFile(filePath, fixture)

    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: `versions-rollback-${kind}`,
      openFile: filePath,
    })
    try {
      const { app } = launched
      if (kind === 'docs') {
        await app
          .evaluate(({ dialog }) => {
            dialog.showMessageBox = (async () => ({
              response: 3,
              checkboxChecked: false,
            })) as typeof dialog.showMessageBox
          })
          .catch(() => {})
      }
      let page = await waitForPageWithUrl(
        app,
        kind === 'docs' ? '://docs/' : kind === 'markdown' ? '://markdown/' : '://sheets/',
      )
      await page.waitForTimeout(2500)
      const chrome = await shellChrome(app)
      await chrome.locator('.tab-versions-btn').click()
      const drawer = chrome.locator('.sv-drawer')
      await expect(drawer).toBeVisible({ timeout: 20_000 })
      await page.waitForTimeout(2000)

      // three versions: ONE, TWO, THREE (head = THREE)
      await rollbackEdit(kind, page, app, 'ONE')
      await rollbackEdit(kind, page, app, 'TWO')
      await rollbackEdit(kind, page, app, 'THREE')
      await expect
        .poll(() => drawer.locator('.sv-node').count(), { timeout: 45_000 })
        .toBeGreaterThanOrEqual(3)
      const headBefore = await newestStored(launched, filePath, kind)
      expect(headBefore?.text).toContain('THREE')

      // ── roll back to the INTERMEDIATE version (TWO), selected by its stored
      // content rather than a list index (autosave can add nodes in between)
      const all = await listVersions({ userDataDir: launched.userDataDir, docPath: filePath })
      let twoShort: string | null = null
      for (const v of all) {
        const bytes = await readVersion({
          userDataDir: launched.userDataDir,
          docPath: filePath,
          oid: v.oid,
        })
        if (!bytes) continue
        const text = await storedText(kind, bytes)
        const hay = text ?? Buffer.from(bytes).toString('latin1')
        if (hay.includes('TWO') && !hay.includes('THREE')) {
          twoShort = v.shortOid
          break
        }
      }
      expect(twoShort).toBeTruthy()
      await waitListStable(drawer)
      const twoNode = drawer.locator('.sv-node', { hasText: twoShort! }).first()
      await twoNode.locator('.sv-restore-btn').click()
      await expect(drawer.locator('.sv-confirm')).toBeVisible({ timeout: 10_000 })
      await drawer.locator('.sv-confirm .sv-restore-btn').click()

      const diskText = async (): Promise<string> => {
        if (kind === 'markdown') return readFile(filePath, 'utf8')
        if (kind === 'docs') {
          const zip = await JSZip.loadAsync(await readFile(filePath))
          return (await zip.file('word/document.xml')!.async('string')).replace(/<[^>]+>/g, '')
        }
        // strings live compressed inside the zip: unpack the text parts
        const zip = await JSZip.loadAsync(await readFile(filePath))
        const parts: string[] = []
        for (const f of zip.file(/.+/) ?? []) {
          if (/sharedStrings\.xml$|worksheets\/[^/]+\.xml$/i.test(f.name)) {
            parts.push((await f.async('string')).replace(/<[^>]+>/g, ' '))
          }
        }
        return parts.join(' ')
      }
      if (kind === 'docs') {
        // docx restore loads into the editor; the disk keeps THREE until the
        // next save, so the rolled-back state is asserted in the editor
        await expect(page.locator('.doc-page', { hasText: 'MARK-TWO' })).toBeVisible({
          timeout: 30_000,
        })
        await expect(page.locator('.doc-page p', { hasText: 'MARK-THREE' })).toHaveCount(0)
        // the restored content is unsaved work: the panel must show it as
        // editor-dirty with a diff against HEAD (never as "clean")
        await expect
          .poll(
            async () =>
              (
                await drawer
                  .locator('.sv-changes-text')
                  .first()
                  .innerText()
                  .catch(() => '')
              ).includes('Unsaved'),
            { timeout: 8_000, message: 'restored docx shows as unsaved in the panel' },
          )
          .toBe(true)
      } else {
        // md/sheets: restore replaces the disk and reloads the tab
        await expect
          .poll(
            async () => {
              const text = await diskText()
              return text.includes('TWO') && !text.includes('THREE')
            },
            { timeout: 30_000, message: 'rolled back to TWO' },
          )
          .toBe(true)
        // the restore closed and reopened the tab: the old view is gone
        page =
          kind === 'markdown'
            ? await waitForNewMarkdownPage(app, [page])
            : await waitForPageWithUrl(app, '://sheets/')
        await page.waitForTimeout(1500)
      }

      // ── continue working from the rolled-back state: a new version lands
      // on top of TWO and THREE stays out of the history's head
      await rollbackEdit(kind, page, app, 'FOUR')
      await expect
        .poll(
          async () => {
            const text = await diskText()
            return text.includes('FOUR') && !text.includes('THREE')
          },
          { timeout: 30_000, message: 'continued from TWO without THREE' },
        )
        .toBe(true)
      await expect
        .poll(() => drawer.locator('.sv-node').count(), { timeout: 30_000 })
        .toBeGreaterThanOrEqual(4)
      // the stored NEWEST version carries FOUR and not THREE, and its oid is
      // a fresh commit (not the restored old oid)
      const headAfter = await newestStored(launched, filePath, kind)
      expect(headAfter?.text).toContain('FOUR')
      expect(headAfter?.text).not.toContain('THREE')
      expect(headAfter?.oid).not.toBe(headBefore?.oid)
      // the panel is still open and now lists the new continuation version
      await expect(drawer).toBeVisible()
      await expect.poll(() => drawer.locator('.sv-node').count()).toBeGreaterThanOrEqual(4)
    } finally {
      await closeAndSaveVideo(launched, `versions-rollback-${kind}`)
    }
  })
}

for (const c of CASES) {
  test(`unified versions panel reacts and commits iteratively: ${c.kind}`, async () => {
    test.setTimeout(300_000)
    const dir = await mkdtemp(join(tmpdir(), `genoffice-unified-${c.kind}-`))
    const filePath = join(dir, c.file)
    await writeFile(filePath, await c.fixture())

    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: `versions-unified-${c.kind}`,
      openFile: filePath,
    })
    try {
      const { app } = launched
      if (c.kind === 'docs') {
        // a stray Save-changes dialog mid-test would block the window for the
        // whole poll: answer it with Cancel
        await app
          .evaluate(({ dialog }) => {
            dialog.showMessageBox = (async () => ({
              response: 3,
              checkboxChecked: false,
            })) as typeof dialog.showMessageBox
          })
          .catch(() => {})
      }
      const page = await waitForPageWithUrl(app, c.url)
      await page.waitForTimeout(2500)

      // open the drawer the way a user does: the clock on the tab strip
      const chrome = await shellChrome(app)
      await chrome.locator('.tab-versions-btn').click()
      const drawer = chrome.locator('.sv-drawer')
      await expect(drawer).toBeVisible({ timeout: 20_000 })
      await expect(drawer.locator('.sv-section').first()).toBeVisible({ timeout: 10_000 })
      await expect(drawer.locator('.sv-commit-input')).toBeVisible({ timeout: 10_000 })
      // let the open-time list fetch settle before basing counts on it
      await page.waitForTimeout(2000)
      const countNodes = async (): Promise<number> => drawer.locator('.sv-node').count()
      const baseCount = await countNodes()

      // ── a fresh document must read clean, not "differs from last commit"
      await expect(drawer.locator('.sv-changes-indicator')).toBeHidden({ timeout: 8_000 })

      // ── bug 1: a save repaints the list WITHOUT any click on the panel
      if (c.edit) {
        await c.edit(page, app)
        await expect
          .poll(() => countNodes(), { timeout: 45_000, message: 'saved version appears' })
          .toBeGreaterThan(baseCount)
        const stored = await newestStored(launched, filePath, c.kind)
        expect(stored?.text ?? '').toContain(c.initialMarker!)
        // a save-triggered version is the GREEN "Save" source (docs also has
        // the base "On open" version at the bottom of the list)
        const savedNode = drawer.locator('.sv-node', { hasText: 'Save' }).first()
        await expect(savedNode.locator('.sv-source')).toHaveText('Save')
        await expect
          .poll(
            async () =>
              savedNode.locator('.sv-dot').evaluate((el) => getComputedStyle(el).backgroundColor),
            { timeout: 5_000 },
          )
          .toBe('rgb(16, 124, 65)')
      } else {
        // no cheap UI edit: the first panel commit starts this history
        await drawer.locator('.sv-commit-input').fill('e2e-boot')
        await drawer.locator('.sv-commit-btn').click()
        await expect
          .poll(async () => drawer.locator('.sv-message', { hasText: 'e2e-boot' }).count(), {
            timeout: 30_000,
            message: 'first commit starts the history',
          })
          .toBeGreaterThanOrEqual(1)
        const stored = await newestStored(launched, filePath, c.kind)
        expect(stored?.message).toBe('e2e-boot')
        // the first panel Commit is the BLUE "Commit" source
        const bootNode = drawer.locator('.sv-node').first()
        await expect(bootNode.locator('.sv-source')).toHaveText('Commit')
        await expect
          .poll(
            async () =>
              bootNode.locator('.sv-dot').evaluate((el) => getComputedStyle(el).backgroundColor),
            { timeout: 5_000 },
          )
          .toBe('rgb(15, 127, 255)')
      }

      // ── unsaved live-buffer edits: the panel flips to "Unsaved changes"
      // within ~1s and Commit captures the buffer content (not the disk)
      if (c.preCommit) {
        await c.preCommit(page, app)
        await expect
          .poll(
            async () =>
              (
                await drawer
                  .locator('.sv-changes-text')
                  .first()
                  .innerText()
                  .catch(() => '')
              ).includes('Unsaved'),
            { timeout: 6_000, message: 'editor dirty flips CHANGES without a click' },
          )
          .toBe(true)
        const before = await countNodes()
        await drawer.locator('.sv-commit-input').fill('e2e-buffer')
        await drawer.locator('.sv-commit-btn').click()
        await expect
          .poll(async () => drawer.locator('.sv-message', { hasText: 'e2e-buffer' }).count(), {
            timeout: 30_000,
            message: 'named live-buffer commit in the timeline',
          })
          .toBeGreaterThanOrEqual(1)
        expect(await countNodes()).toBeGreaterThan(before)
        const stored = await newestStored(launched, filePath, c.kind)
        expect(stored?.message).toBe('e2e-buffer')
        expect(stored?.text ?? '').toContain(c.bufferMarker!)
        // the named panel commit is the BLUE "Commit" source
        const commitNode = drawer.locator('.sv-node').first()
        await expect(commitNode.locator('.sv-source')).toHaveText('Commit')
        await expect
          .poll(
            async () =>
              commitNode.locator('.sv-dot').evaluate((el) => getComputedStyle(el).backgroundColor),
            { timeout: 5_000 },
          )
          .toBe('rgb(15, 127, 255)')
        // clean the editor so the next phase exercises the disk path
        if (c.clearDirty) {
          await c.clearDirty(page, app)
        }
        await expect(drawer.locator('.sv-changes-indicator')).toBeHidden({ timeout: 10_000 })
      }

      // ── an external working-tree change flips CHANGES on its own
      await externalEdit(c.kind, filePath, 1)
      await expect
        .poll(async () => drawer.locator('.sv-changes-indicator').count(), {
          timeout: 8_000,
          message: 'external change flips CHANGES without a click',
        })
        .toBeGreaterThanOrEqual(1)

      // ── the changes line carries +N/−N or the Diff fallback, and opens
      // the HEAD → buffer/disk diff containing the change
      const statBtn = drawer
        .locator('.sv-changes-stat-add, .sv-changes-stat-del, .sv-changes-stat-diff')
        .first()
      await expect(statBtn).toBeVisible({ timeout: 10_000 })
      if (c.textExtract) {
        await expect(
          drawer.locator('.sv-changes-stat-add, .sv-changes-stat-del').first(),
        ).toBeVisible({ timeout: 10_000 })
      }
      await statBtn.click()
      await expect(drawer.locator('.sv-overlay .sv-modal')).toBeVisible({ timeout: 15_000 })
      if (c.kind !== 'slides' && c.kind !== 'pdf') {
        await expect(drawer.locator('.sv-overlay .sv-modal')).toContainText('EXT-1', {
          timeout: 15_000,
        })
      }
      await drawer.locator('.sv-overlay .sv-modal .sv-close-btn').click()
      await expect(drawer.locator('.sv-overlay .sv-modal')).toBeHidden({ timeout: 10_000 })

      // ── named commit #1 captures the external change; the stored bytes
      // carry the marker (not just a new timeline node)
      const before1 = await countNodes()
      await drawer.locator('.sv-commit-input').fill('e2e-unified-1')
      await drawer.locator('.sv-commit-btn').click()
      await expect
        .poll(async () => drawer.locator('.sv-message', { hasText: 'e2e-unified-1' }).count(), {
          timeout: 30_000,
          message: 'named commit #1 in the timeline',
        })
        .toBeGreaterThanOrEqual(1)
      expect(await countNodes()).toBeGreaterThan(before1)
      const stored1 = await newestStored(launched, filePath, c.kind)
      expect(stored1?.message).toBe('e2e-unified-1')
      expect(c.textExtract ? (stored1?.text ?? '') : (stored1?.raw ?? '')).toContain('EXT-1')

      // ── iterative committing: another change, another named commit
      await externalEdit(c.kind, filePath, 2)
      await expect
        .poll(async () => drawer.locator('.sv-changes-indicator').count(), {
          timeout: 8_000,
          message: 'second external change flips CHANGES',
        })
        .toBeGreaterThanOrEqual(1)
      await drawer.locator('.sv-commit-input').fill('e2e-unified-2')
      await drawer.locator('.sv-commit-btn').click()
      await expect
        .poll(async () => drawer.locator('.sv-message', { hasText: 'e2e-unified-2' }).count(), {
          timeout: 30_000,
          message: 'named commit #2 in the timeline',
        })
        .toBeGreaterThanOrEqual(1)
      const stored2 = await newestStored(launched, filePath, c.kind)
      expect(stored2?.message).toBe('e2e-unified-2')
      expect(c.textExtract ? (stored2?.text ?? '') : (stored2?.raw ?? '')).toContain('EXT-2')
      // the panel is clean right after the commit (eager refresh, no waiting)
      await expect(drawer.locator('.sv-changes-indicator')).toBeHidden({ timeout: 8_000 })

      // ── version-vs-version diff includes the changed marker
      await waitListStable(drawer)
      const nodes = await countNodes()
      expect(nodes).toBeGreaterThanOrEqual(2)
      await drawer.locator('.sv-node').nth(0).locator('.sv-line').click()
      await drawer
        .locator('.sv-node')
        .nth(nodes - 1)
        .locator('.sv-line')
        .click()
      await expect(drawer.locator('.sv-overlay .sv-modal').first()).toBeVisible({
        timeout: 20_000,
      })
      if (c.textExtract) {
        await expect(drawer.locator('.sv-overlay .sv-modal').first()).toContainText('EXT-2', {
          timeout: 20_000,
        })
      }
      await drawer.locator('.sv-overlay .sv-modal .sv-close-btn').click()
      await expect(drawer.locator('.sv-overlay .sv-modal')).toBeHidden({ timeout: 10_000 })

      // ── restore round-trip (markdown: the oldest save wins on disk, the
      // panel stays reactive and reports the restored disk as uncommitted)
      if (c.kind === 'markdown') {
        await waitListStable(drawer)
        await drawer.locator('.sv-node').last().locator('.sv-restore-btn').click()
        await expect(drawer.locator('.sv-confirm')).toBeVisible({ timeout: 10_000 })
        await drawer.locator('.sv-confirm .sv-restore-btn').click()
        await expect
          .poll(
            async () => {
              const text = await readFile(filePath, 'utf8')
              return text.includes('ZZMARK-ONE') && !text.includes('ZZMARK-TWO')
            },
            { timeout: 20_000, message: 'restored disk content' },
          )
          .toBe(true)
        await expect
          .poll(async () => drawer.locator('.sv-changes-indicator').count(), {
            timeout: 8_000,
            message: 'restored disk shows as uncommitted',
          })
          .toBeGreaterThanOrEqual(1)
      }
    } finally {
      await closeAndSaveVideo(launched, `versions-unified-${c.kind}`)
    }
  })
}
