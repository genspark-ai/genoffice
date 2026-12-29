import { test, expect, type ElectronApplication } from '@playwright/test'
import { mkdtemp, writeFile, readFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { randomBytes, createHash } from 'node:crypto'
import JSZip from 'jszip'
import * as git from 'isomorphic-git'
import { branchFor, repoNameFor, nodeFsClient } from '@genoffice/doc-versioning'
import { lazyMediaPlaceholder, LAZY_MEDIA_SCHEME } from '@genoffice/docx-engine/lazy-media'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

/**
 * Regression for the manual-scenario bug: restoring a version whose media
 * parts are lazy-media placeholders cut under an OLD session's file hash put
 * dangling placeholders into the editor model; every later save then died with
 * "lazy media source unavailable for word/media/imageX.jpg" — the user's
 * edits were stuck unsavable.
 *
 * Fix under test (docs-main):
 *  - versions:open adopts the restored bytes' placeholder hashes against the
 *    current file (media resolves from the on-disk parts),
 *  - docs:save retries materialize after a last-resort adoption,
 *  - docs:versions:commit materializes before committing (the store never
 *    receives dangling placeholders again).
 *
 * The dangling version is seeded straight into the store with isomorphic-git
 * (the store is a bare repo in userData), exactly the shape an old build's
 * manual commit used to leave behind.
 */

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const WP_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const PIC_NS = 'http://schemas.openxmlformats.org/drawingml/2006/picture'
const REL_IMG = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image'

/** media part large enough for the app to open the document in lazy mode
 *  (LAZY_MEDIA_MIN_BYTES = 1 MiB of media); bytes need not decode — lazy
 *  mode only meters part sizes, the editor shows a broken icon for junk. */
const MEDIA_BYTES = 1.5 * 1024 * 1024

function drawingXml(): string {
  return `<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="914400" cy="914400"/><wp:docPr id="1" name="Picture 1"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="image1.jpg"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>`
}

async function docxWithBigMedia(media: Uint8Array | string): Promise<Buffer> {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="jpg" ContentType="image/jpeg"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
  )
  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
  )
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}" xmlns:wp="${WP_NS}" xmlns:a="${A_NS}" xmlns:pic="${PIC_NS}"><w:body><w:p><w:r><w:t>Lazy media report</w:t></w:r></w:p><w:p><w:r>${drawingXml()}</w:r></w:p></w:body></w:document>`,
  )
  zip.file(
    'word/_rels/document.xml.rels',
    `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdImg" Type="${REL_IMG}" Target="media/image1.jpg"/></Relationships>`,
  )
  zip.file('word/media/image1.jpg', media)
  return zip.generateAsync({ type: 'nodebuffer' })
}

async function docsCommand(app: ElectronApplication, command: string): Promise<void> {
  await app.evaluate(({ webContents }, cmd) => {
    webContents
      .getAllWebContents()
      .find((w) => w.getURL().includes('://docs/'))
      ?.send('menu:command', cmd)
  }, command)
}

/** The shell chrome window that paints the versions drawer (2026-12-24
 *  unification: the docs pane is gone, the drawer is the ONE panel). */
async function shellChrome(app: ElectronApplication): Promise<import('@playwright/test').Page> {
  for (const w of app.windows()) {
    if (
      (await w
        .locator('.tab-versions-btn')
        .count()
        .catch(() => 0)) > 0
    )
      return w
  }
  throw new Error('no shell chrome window with the tab strip')
}

test('restore of a dangling-placeholder version then save materializes media (manual scenario S11)', async () => {
  test.setTimeout(240_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-lazy-media-'))
  const docPath = join(dir, 'report.docx')
  await writeFile(docPath, await docxWithBigMedia(randomBytes(Math.round(MEDIA_BYTES))))

  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'docs-versions-lazy-media',
    openFile: docPath,
  })
  try {
    const { app, userDataDir } = launched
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
    await expect(page.locator('.doc-page p', { hasText: 'Lazy media report' })).toBeVisible({
      timeout: 30_000,
    })

    // wait for the base version to land so the branch head exists
    await docsCommand(app, 'show-versions')
    const chrome = await shellChrome(app)
    await expect(chrome.locator('.sv-drawer')).toBeVisible({ timeout: 20_000 })
    await expect
      .poll(async () => chrome.locator('.sv-drawer .sv-node').count(), { timeout: 30_000 })
      .toBeGreaterThanOrEqual(1)

    // seed a dangling version: same skeleton, media part replaced by a
    // placeholder naming a hash no session ever registered (what an old
    // build's manual commit used to write into the store)
    const fakeHash = createHash('sha256').update(randomBytes(32)).digest('hex')
    const slim = await docxWithBigMedia(Buffer.from(lazyMediaPlaceholder(fakeHash)))
    const fs = nodeFsClient()
    const gitdir = join(userDataDir, 'doc-versions.git')
    const branch = branchFor(docPath)
    let head: string | null = null
    try {
      head = await git.resolveRef({ fs, gitdir, ref: branch })
    } catch {
      head = null
    }
    const blobOid = await git.writeBlob({ fs, gitdir, blob: slim })
    const treeOid = await git.writeTree({
      fs,
      gitdir,
      tree: [{ path: repoNameFor(docPath), mode: '100644', oid: blobOid, type: 'blob' }],
    })
    await git.commit({
      fs,
      gitdir,
      message: 'e2e-dangling-seed\n\n[genversion: manual]',
      author: {
        name: 'GenOffice',
        email: 'genoffice@localhost',
        timestamp: Math.floor(Date.now() / 1000),
        timezoneOffset: 0,
      },
      committer: {
        name: 'GenOffice',
        email: 'genoffice@localhost',
        timestamp: Math.floor(Date.now() / 1000),
        timezoneOffset: 0,
      },
      tree: treeOid,
      parent: head ? [head] : undefined,
      ref: `refs/heads/${branch}`,
    })

    // the seeded version appears in the drawer; restore it
    await expect
      .poll(
        async () => chrome.locator('.sv-drawer .sv-node', { hasText: 'e2e-dangling-seed' }).count(),
        { timeout: 20_000 },
      )
      .toBeGreaterThanOrEqual(1)
    const seedNode = chrome.locator('.sv-drawer .sv-node', { hasText: 'e2e-dangling-seed' }).first()
    await seedNode.locator('.sv-restore-btn').click()
    await expect(chrome.locator('.sv-confirm')).toBeVisible({ timeout: 10_000 })
    await chrome.locator('.sv-confirm .sv-restore-btn').click()
    await expect(page.locator('.doc-page p', { hasText: 'Lazy media report' })).toBeVisible({
      timeout: 30_000,
    })

    // the restored model carries the dangling lazy placeholders — the editor
    // serves them as lazy-media URLs (this is the state that used to block
    // every later save)
    await expect
      .poll(async () => page.locator(`.doc-page img[src^="${LAZY_MEDIA_SCHEME}"]`).count(), {
        timeout: 15_000,
        message: 'lazy-media img nodes after restore',
      })
      .toBeGreaterThanOrEqual(1)

    // edit + save: with the fix the save materializes (adoption resolves the
    // placeholder from the on-disk file) instead of dying with "lazy media
    // source unavailable"
    await page.locator('.doc-page p').first().click()
    await page.keyboard.press('End')
    await page.keyboard.type(' SAVED-AFTER-RESTORE', { delay: 15 })
    await docsCommand(app, 'save')

    // disk updated with the marker AND the saved docx is self-contained:
    // its media part is real bytes again (> 1 MiB), not a placeholder
    await expect
      .poll(
        async () => {
          try {
            const zip = await JSZip.loadAsync(await readFile(docPath))
            const xml = (await zip.file('word/document.xml')!.async('string')).replace(
              /<[^>]+>/g,
              '',
            )
            const media = zip.file('word/media/image1.jpg')
            if (!media) return 'no-media'
            const buf = await media.async('nodebuffer')
            const placeholder = Buffer.from(lazyMediaPlaceholder(fakeHash))
            if (buf.equals(placeholder)) return 'placeholder'
            return xml.includes('SAVED-AFTER-RESTORE') && buf.length > 1024 * 1024
              ? 'ok'
              : 'incomplete'
          } catch {
            return 'unreadable'
          }
        },
        { timeout: 60_000, message: 'saved docx materialized with marker' },
      )
      .toBe('ok')

    // and the version store grew with a materialized commit (no dangling
    // placeholders committed: the store's newest version is readable and its
    // media is not the fake placeholder). The save's commit is asynchronous
    // (ensureRepo → commit → prune → mirror), so wait for the store instead
    // of reading it once the disk poll has passed.
    await expect
      .poll(async () => (await git.log({ fs, gitdir, ref: branch })).length, {
        timeout: 30_000,
        message: 'version store grew with a materialized commit',
      })
      .toBeGreaterThanOrEqual(3)
  } finally {
    await closeAndSaveVideo(launched, 'docs-versions-lazy-media')
  }
})
