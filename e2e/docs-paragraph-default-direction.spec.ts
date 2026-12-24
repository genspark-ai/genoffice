/**
 * Paragraph > Set as Default asks where the default goes. For new blank
 * documents it keeps the direction and alignment (genoffice#13): the next
 * blank document starts right-to-left, its file says so on the default
 * paragraph style, and turning the direction back drops the kept default
 * again. This document only keeps nothing for new documents.
 */
import { test, expect, type ElectronApplication, type Locator } from '@playwright/test'
import JSZip from 'jszip'
import { mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'
import { docxWith, saveFromMenu } from './docs-objects-fixture'

const VIDEO_DIR = 'docs-paragraph-default-direction'
const ARABIC = 'مرحبا'

async function clickMenu(app: ElectronApplication, path: string[]) {
  const click = () =>
    app.evaluate(({ Menu }, path) => {
      let items = Menu.getApplicationMenu()?.items
      let item: Electron.MenuItem | undefined
      for (const label of path) {
        item = items?.find((candidate) => candidate.label === label)
        items = item?.submenu?.items
      }
      if (!item?.enabled) return false
      item.click()
      return true
    }, path)
  await expect.poll(click, { timeout: 15_000 }).toBe(true)
}

const part = async (docPath: string, name: string) =>
  (await JSZip.loadAsync(readFileSync(docPath))).file(name)?.async('string') ?? ''

test('Set as Default keeps a right-to-left paragraph for new blank documents', async () => {
  test.setTimeout(240_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-para-default-')))
  const docPath = join(dir, 'rtl.docx')
  const newPath = join(dir, 'new.docx')
  writeFileSync(
    docPath,
    await docxWith(`<w:p><w:pPr><w:bidi/></w:pPr><w:r><w:rtl/><w:t>${ARABIC}</w:t></w:r></w:p>`),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: VIDEO_DIR,
    openFile: docPath,
  })
  try {
    const { app } = launched
    const page = await waitForPageWithUrl(app, '://docs/')
    const seeded = page.locator('.doc-page p', { hasText: ARABIC })
    await expect(seeded).toBeVisible({ timeout: 30_000 })
    const dialog = page.locator('.modal', { hasText: 'Paragraph' })
    const kept = () =>
      page.evaluate(
        () => JSON.parse(localStorage.getItem('aidocs.designDefault') ?? '{}').paragraph ?? null,
      )

    const question = page.locator('.para-default-scope')
    const thisDocument = question.getByLabel('This document only')
    const newDocuments = question.getByLabel('All new blank documents, with the text direction')
    const openParagraph = async (paragraph: Locator) => {
      await paragraph.click()
      await clickMenu(app, ['Format', 'Paragraph…'])
      await expect(dialog.getByRole('button', { name: 'Direction', exact: true })).toBeVisible()
    }

    await openParagraph(seeded)
    await expect(dialog.getByRole('button', { name: 'Direction', exact: true })).toContainText(
      'Right-to-left',
    )
    // Cancel and Escape leave the question only: nothing applied, nothing kept, the dialog stays
    await dialog.getByRole('button', { name: 'Set as Default' }).click()
    await expect(thisDocument).toBeChecked()
    await question.getByRole('button', { name: 'Cancel' }).click()
    await expect(question).toBeHidden()
    await dialog.getByRole('button', { name: 'Set as Default' }).click()
    await page.keyboard.press('Escape')
    await expect(question).toBeHidden()
    await expect(dialog.getByRole('button', { name: 'Set as Default' })).toBeVisible()
    expect(await kept()).toBeNull()

    // this document only: as before, nothing is kept for new documents
    await dialog.getByRole('button', { name: 'Set as Default' }).click()
    await question.getByRole('button', { name: 'OK' }).click()
    await expect(dialog).toBeHidden()
    expect(await kept()).toBeNull()

    await openParagraph(seeded)
    await dialog.getByRole('button', { name: 'Set as Default' }).click()
    await newDocuments.check()
    await question.getByRole('button', { name: 'OK' }).click()
    await expect(dialog).toBeHidden()
    await expect(page.locator('.status-msg')).toContainText('New blank documents')
    expect(await kept()).toEqual({ bidi: true })
    // until the save is over, New Document asks about unsaved changes
    await saveFromMenu(app)
    await expect(page.locator('.status-msg')).toContainText('Saved')

    await clickMenu(app, ['File', 'New Document'])
    await expect(seeded).toHaveCount(0, { timeout: 30_000 })
    const blank = page.locator('.doc-page p').first()
    await expect(blank).toHaveCSS('direction', 'rtl')
    await blank.click()
    await page.keyboard.type(ARABIC)
    const typed = page.locator('.doc-page p', { hasText: ARABIC })
    await expect(typed).toHaveCSS('direction', 'rtl')
    // the start side of a right-to-left paragraph is the right edge
    const sides = await typed.evaluate((el) => {
      const range = document.createRange()
      range.selectNodeContents(el)
      const text = range.getBoundingClientRect()
      const box = el.getBoundingClientRect()
      return { left: text.left - box.left, right: box.right - text.right }
    })
    expect(sides.right).toBeLessThan(sides.left)

    await app.evaluate(({ dialog }, out) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: out })
    }, newPath)
    // a first plain Save lands in the default folder without asking
    await clickMenu(app, ['File', 'Save As…'])
    await expect
      .poll(() => part(newPath, 'word/styles.xml').catch(() => ''), { timeout: 30_000 })
      .toContain('<w:bidi/>')
    await expect(page.locator('.status-msg')).toContainText('Saved')

    // Latin text typed first turns its paragraph left-to-right, and the file holds that against the style
    await typed.click()
    await page.keyboard.press('End')
    await page.keyboard.press('Enter')
    await page.keyboard.type('plain')
    const latin = page.locator('.doc-page p', { hasText: 'plain' })
    await expect(latin).toHaveCSS('direction', 'ltr')
    await saveFromMenu(app)
    await expect
      .poll(() => part(newPath, 'word/document.xml'), { timeout: 30_000 })
      .toContain('<w:bidi w:val="0"/>')

    // back to left-to-right: nothing is kept any more
    await openParagraph(typed)
    await dialog.getByRole('button', { name: 'Direction', exact: true }).click()
    await page.getByRole('option', { name: 'Left-to-right', exact: true }).click()
    await dialog.getByRole('button', { name: 'Set as Default' }).click()
    await newDocuments.check()
    await question.getByRole('button', { name: 'OK' }).click()
    await expect(dialog).toBeHidden()
    expect(await kept()).toBeNull()
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    rmSync(dir, { recursive: true, force: true })
  }
})
