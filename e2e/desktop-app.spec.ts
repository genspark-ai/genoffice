/**
 * The desktop app (apps/desktop): the editors' builds in Electron windows with
 * the desktop host. Needs `npm run build` and `npm run build -w
 * @genoffice/desktop` first; on Linux without a display, run under xvfb-run.
 *
 * System dialogs cannot be clicked from a test, so the tests replace
 * dialog.showSaveDialog / showOpenDialog in the main process with answers.
 */
import { _electron, expect, test, type ElectronApplication, type Page } from '@playwright/test'
import { existsSync } from 'node:fs'
import { copyFile, mkdtemp, readFile, rm, stat } from 'node:fs/promises'
import { createRequire } from 'node:module'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { writeFile } from 'node:fs/promises'
import JSZip from 'jszip'
import { textPdf } from './pdf-fixture'

const ROOT = resolve(__dirname, '..')
const SHELL = join(ROOT, 'apps/desktop')
// the electron package's main export is the path of its binary
const ELECTRON = createRequire(__filename)('electron') as string
const DOCX = join(
  ROOT,
  'packages/docx-engine/tests/fixtures/truths/builtin-normal-no-styles/probe.docx',
)
const PPTX = join(ROOT, 'packages/pptx-engine/tests/fixtures/05_unicode_cjk_emoji.pptx')

test.skip(!existsSync(join(SHELL, 'out/main.cjs')), 'build the desktop shell first')

let dir = ''
let userData = ''
test.beforeEach(async () => {
  dir = await mkdtemp(join(tmpdir(), 'desktop-e2e-'))
  userData = await mkdtemp(join(tmpdir(), 'desktop-profile-'))
})
test.afterEach(async () => {
  await rm(dir, { recursive: true, force: true })
  await rm(userData, { recursive: true, force: true })
})

async function launch(files: string[] = []): Promise<ElectronApplication> {
  const app = await _electron.launch({
    executablePath: ELECTRON,
    // root in a container cannot use Chromium's sandbox
    args: [
      ...(process.platform === 'linux' ? ['--no-sandbox'] : []),
      `--user-data-dir=${userData}`,
      SHELL,
      ...files,
    ],
  })
  // closing a window with unsaved work asks first; at the end of a test, close anyway
  await app.evaluate(({ dialog }) => {
    dialog.showMessageBoxSync = (() => 0) as never
  })
  return app
}

/** a new editor window from the home window's tile, once its editor is up */
async function newDocument(app: ElectronApplication, site: string): Promise<Page> {
  const home = await windowFor(app, 'home')
  const [editor] = await Promise.all([windowFor(app, site), home.click(`.tile[data-app=${site}]`)])
  await editor.waitForLoadState('load')
  return editor
}

/** the window showing `site` (docs, sheets, slides, home) */
async function windowFor(app: ElectronApplication, site: string): Promise<Page> {
  const match = (p: Page) => p.url().startsWith(`genoffice://${site}/`)
  const found = app.windows().find(match)
  if (found) return found
  return app.waitForEvent('window', { predicate: match })
}

async function bodyText(path: string): Promise<string> {
  const zip = await JSZip.loadAsync(await readFile(path))
  return (await zip.file('word/document.xml')!.async('string')).replace(/<[^>]+>/g, '')
}

test('starts on the home window and opens a new editor per tile', async () => {
  const app = await launch()
  const home = await windowFor(app, 'home')
  await expect(home.locator('.tile[data-app] .label')).toHaveText([
    'Word document',
    'Excel workbook',
    'PowerPoint presentation',
  ])
  for (const site of ['docs', 'sheets', 'slides']) {
    const [editor] = await Promise.all([
      windowFor(app, site),
      home.click(`.tile[data-app=${site}]`),
    ])
    await editor.waitForLoadState('load')
    expect(await editor.evaluate(() => window.genofficeDesktop?.version)).toBe(1)
  }
  await app.close()
})

test('a document opened from the OS saves back into its file', async () => {
  const path = join(dir, 'Report.docx')
  await copyFile(DOCX, path)
  const before = await stat(path)
  const app = await launch([path])
  const word = await windowFor(app, 'docs')
  await expect(word).toHaveTitle(/Report/)
  await expect(word.locator('.ProseMirror')).toContainText('Forty characters')

  await word.locator('.ProseMirror p').first().click()
  await word.keyboard.press('Home')
  await word.keyboard.type('Desktop ')
  await word.keyboard.press('Control+s')
  await expect
    .poll(async () => (await stat(path)).mtimeMs, { timeout: 20_000 })
    .toBeGreaterThan(before.mtimeMs)
  expect(await bodyText(path)).toContain('Desktop Forty characters')

  await app.close()

  // the next launch lists it under Recent, and opens it from there
  const again = await launch()
  const home = await windowFor(again, 'home')
  await expect(home.locator('#recent button')).toContainText(['Report.docx'])
  const [reopened] = await Promise.all([
    windowFor(again, 'docs'),
    home.locator('#recent button', { hasText: 'Report.docx' }).click(),
  ])
  await expect(reopened.locator('.ProseMirror')).toContainText('Desktop Forty characters')
  await again.close()
})

test('a PDF from the OS opens in the PDF editor inside Word', async () => {
  const path = join(dir, 'Statement.pdf')
  await writeFile(path, textPdf(['A statement opened from the desktop']))
  const app = await launch([path])
  const word = await windowFor(app, 'docs')
  const frame = word.frameLocator('iframe.pdf-view-frame')
  await expect(frame.locator('.textLayer').first()).toContainText(
    'A statement opened from the desktop',
    { timeout: 60_000 },
  )
  await expect(word).toHaveTitle('Statement.pdf')
  await expect(frame.getByRole('button', { name: 'Edit in Word' })).toBeVisible()
  await app.close()
})

test('Save As writes where the save dialog says, and later saves go there', async () => {
  const target = join(dir, 'New Document.docx')
  const app = await launch()
  await app.evaluate(({ dialog }, filePath) => {
    dialog.showSaveDialog = (async () => ({ canceled: false, filePath })) as never
  }, target)
  const word = await newDocument(app, 'docs')
  await expect(word.locator('.ProseMirror')).toBeVisible()
  await expect(word).toHaveTitle(/Untitled/)
  await word.locator('.ProseMirror').click()
  await word.keyboard.type('Written on the desktop')
  await word.keyboard.press('Control+s')
  await expect.poll(() => existsSync(target), { timeout: 20_000 }).toBe(true)
  expect(await bodyText(target)).toContain('Written on the desktop')
  await expect(word).toHaveTitle(/New Document/)

  // the next save writes the same file without asking again
  const asked = await app.evaluate(({ dialog }) => {
    let count = 0
    dialog.showSaveDialog = (async () => {
      count++
      return { canceled: true, filePath: '' }
    }) as never
    ;(globalThis as { asked?: () => number }).asked = () => count
    return count
  })
  expect(asked).toBe(0)
  const first = (await stat(target)).mtimeMs
  await word.keyboard.type(', twice')
  await word.keyboard.press('Control+s')
  await expect
    .poll(async () => (await stat(target)).mtimeMs, { timeout: 20_000 })
    .toBeGreaterThan(first)
  expect(await bodyText(target)).toContain('Written on the desktop, twice')
  expect(await app.evaluate(() => (globalThis as { asked?: () => number }).asked!())).toBe(0)
  await app.close()
})

test('a page cannot write a file it was not given', async () => {
  const app = await launch()
  await app.evaluate(({ dialog }) => {
    dialog.showSaveDialog = (async () => ({ canceled: true, filePath: '' })) as never
  })
  const word = await newDocument(app, 'docs')
  const stray = join(dir, 'stray.docx')
  const result = await word.evaluate(
    (id) =>
      window.genofficeDesktop!.saveDocument({
        id,
        name: 'stray.docx',
        bytes: new Uint8Array([1, 2, 3]),
        mime: 'application/octet-stream',
        mode: 'save',
      }),
    stray,
  )
  // not a granted path: it falls back to asking, and the user cancelled
  expect(result).toEqual({ ok: false, canceled: true })
  expect(existsSync(stray)).toBe(false)
  // autosave of an ungranted path never asks and never writes
  const auto = await word.evaluate(
    (id) =>
      window.genofficeDesktop!.saveDocument({
        id,
        name: 'stray.docx',
        bytes: new Uint8Array([1]),
        mime: 'application/octet-stream',
        mode: 'auto',
      }),
    stray,
  )
  expect(auto).toEqual({ ok: false, error: 'no-target' })
  expect(existsSync(stray)).toBe(false)
  await app.close()
})

test('a presentation from the OS opens in PowerPoint, and no window reaches the network', async () => {
  const path = join(dir, 'Deck.pptx')
  await copyFile(PPTX, path)
  const app = await launch([path])
  const slides = await windowFor(app, 'slides')
  await expect(slides).toHaveTitle(/Deck/, { timeout: 30_000 })
  // the page's CSP already refuses this; the session must refuse it too,
  // so a window without that CSP still cannot reach out
  const outcome = await app.evaluate(
    ({ BrowserWindow }) =>
      new Promise<string>((done) => {
        const probe = new BrowserWindow({ show: false })
        probe.webContents.once('did-fail-load', () => done('blocked'))
        probe.webContents.once('did-finish-load', () => done('reached'))
        void probe.loadURL('https://example.com/').catch(() => {})
      }),
  )
  expect(outcome).toBe('blocked')
  await app.close()
})
