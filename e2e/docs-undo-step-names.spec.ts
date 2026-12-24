/**
 * Edit > Undo and Edit > Redo name the step they would take, as Word's do
 * ("Undo Typing", "Redo Center"): in the menu bar and on the Undo / Redo
 * buttons beside Save. A step without a name leaves the bare word.
 */
import { test, expect, type ElectronApplication, type Page } from '@playwright/test'
import { mkdtempSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'
import { docxWith, para } from './docs-objects-fixture'

const VIDEO_DIR = 'docs-undo-step-names'

/** the label and state of Edit's first two items: Undo, and Repeat under whichever wording it has */
const editHead = (app: ElectronApplication) =>
  app.evaluate(({ Menu }) => {
    const edit = Menu.getApplicationMenu()?.items.find((item) => item.label === 'Edit')
    return (edit?.submenu?.items ?? [])
      .slice(0, 2)
      .map((item) => ({ label: item.label, enabled: item.enabled }))
  })
const undoLabel = async (app: ElectronApplication) => (await editHead(app))[0]?.label
const repeatLabel = async (app: ElectronApplication) => (await editHead(app))[1]?.label

async function clickEdit(app: ElectronApplication, index: 0 | 1) {
  const click = () =>
    app.evaluate(({ Menu }, index) => {
      const edit = Menu.getApplicationMenu()?.items.find((item) => item.label === 'Edit')
      const item = edit?.submenu?.items[index]
      if (!item?.enabled) return false
      item.click()
      return true
    }, index)
  await expect.poll(click, { timeout: 15_000 }).toBe(true)
}

const paragraph = (page: Page, text: string) =>
  page.locator('.doc-page p', { hasText: text }).first()
const button = (page: Page, label: string) => page.locator(`.qa-btn[aria-label="${label}"]`)

test('Undo and Redo name typing, a formatting command and a deletion, in the menu and on the buttons', async () => {
  test.setTimeout(180_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-undo-names-')))
  const docPath = join(dir, 'names.docx')
  writeFileSync(docPath, await docxWith(para('alpha one') + para('beta two') + para('gamma three')))
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: VIDEO_DIR,
    openFile: docPath,
  })
  try {
    const { app } = launched
    const page = await waitForPageWithUrl(app, '://docs/')
    await expect(paragraph(page, 'alpha one')).toBeVisible({ timeout: 30_000 })
    await paragraph(page, 'alpha one').click()

    // nothing to undo yet: the bare word, greyed out
    await expect
      .poll(() => editHead(app), { timeout: 30_000 })
      .toEqual([
        { label: 'Undo', enabled: false },
        { label: "Can't Repeat", enabled: false },
      ])
    await expect(button(page, 'Undo')).toBeDisabled()
    await expect(button(page, 'Redo')).toBeDisabled()

    await page.keyboard.press('End')
    await page.keyboard.type(' typed')
    await expect(paragraph(page, 'alpha one typed')).toBeVisible()
    await expect.poll(() => undoLabel(app), { timeout: 15_000 }).toBe('Undo Typing')
    await expect(button(page, 'Undo Typing')).toBeEnabled()

    // a ribbon command gives the step its own label
    await paragraph(page, 'beta two').click()
    await page.locator('[data-ribbon-body] button[aria-label^="Center"]').first().click()
    await expect
      .poll(() => paragraph(page, 'beta two').evaluate((el) => getComputedStyle(el).textAlign))
      .toBe('center')
    await expect.poll(() => undoLabel(app), { timeout: 15_000 }).toBe('Undo Center')
    await expect(button(page, 'Undo Center')).toBeEnabled()
    await page.screenshot({ path: test.info().outputPath('undo-center.png') })

    // undone, the step is what Redo names, and Undo names the one before it
    await clickEdit(app, 0)
    await expect
      .poll(() => paragraph(page, 'beta two').evaluate((el) => getComputedStyle(el).textAlign))
      .not.toBe('center')
    await expect.poll(() => repeatLabel(app), { timeout: 15_000 }).toBe('Redo Center')
    await expect.poll(() => undoLabel(app)).toBe('Undo Typing')
    await expect(button(page, 'Redo Center')).toBeEnabled()
    await expect(button(page, 'Undo Typing')).toBeEnabled()

    // redone through the menu, it is Undo's again and there is nothing left to redo
    await clickEdit(app, 1)
    await expect
      .poll(() => paragraph(page, 'beta two').evaluate((el) => getComputedStyle(el).textAlign))
      .toBe('center')
    await expect.poll(() => undoLabel(app), { timeout: 15_000 }).toBe('Undo Center')
    await expect(button(page, 'Redo')).toBeDisabled()

    // a selection deleted with the keyboard
    await paragraph(page, 'gamma three').dblclick({ position: { x: 8, y: 8 } })
    await page.keyboard.press('Backspace')
    await expect(paragraph(page, 'gamma three')).toHaveCount(0)
    await expect.poll(() => undoLabel(app), { timeout: 15_000 }).toBe('Undo Delete')
    await expect(button(page, 'Undo Delete')).toBeEnabled()

    // everything undone, the bare word is back
    await expect
      .poll(
        async () => {
          const undo = (await editHead(app))[0]
          if (undo?.enabled) await page.keyboard.press('ControlOrMeta+z')
          return undo
        },
        { timeout: 30_000 },
      )
      .toEqual({ label: 'Undo', enabled: false })
    await expect(paragraph(page, 'gamma three')).toBeVisible()
    await expect(button(page, 'Undo')).toBeDisabled()
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    rmSync(dir, { recursive: true, force: true })
  }
})

test("a dialog's own Apply and typing in a text box name their step", async () => {
  test.setTimeout(180_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-undo-names-')))
  const docPath = join(dir, 'dialogs.docx')
  writeFileSync(docPath, await docxWith(para('alpha one') + para('beta two') + para('gamma three')))
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: VIDEO_DIR,
    openFile: docPath,
  })
  try {
    const { app } = launched
    const page = await waitForPageWithUrl(app, '://docs/')
    await expect(paragraph(page, 'alpha one')).toBeVisible({ timeout: 30_000 })

    // the Font dialog applies on OK, which is no command of its own
    await paragraph(page, 'alpha one').dblclick({ position: { x: 8, y: 8 } })
    await page.keyboard.press('ControlOrMeta+d')
    const font = page.locator('.modal.font-dialog')
    await expect(font).toBeVisible()
    await font.getByLabel('Small caps').check()
    await font.getByRole('button', { name: 'OK' }).click()
    await expect(font).toHaveCount(0)
    await expect.poll(() => undoLabel(app), { timeout: 15_000 }).toBe('Undo Font')
    await expect(button(page, 'Undo Font')).toBeEnabled()

    // typed into a text box, the text reaches the document when the box is left
    await paragraph(page, 'beta two').click()
    await page.locator('.ribbon-tab', { hasText: 'Insert' }).click()
    await page.locator('.rb-big:not(.rb-group-fold)', { hasText: 'Text Box' }).click()
    await page.locator('.rb-textbox-menu button', { hasText: 'Simple Text Box' }).click()
    const box = page.locator('.doc-page .doc-textbox')
    await expect(box).toHaveCount(1)
    await expect
      .poll(() => page.evaluate(() => !!document.activeElement?.closest('.doc-textbox-editor')), {
        timeout: 15_000,
      })
      .toBe(true)
    await page.keyboard.type('boxed', { delay: 10 })
    await expect(box.locator('.doc-textbox-editor')).toContainText('boxed')
    await paragraph(page, 'gamma three').click()
    await expect.poll(() => undoLabel(app), { timeout: 15_000 }).toBe('Undo Typing')
    await page.screenshot({ path: test.info().outputPath('undo-text-box-typing.png') })
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    rmSync(dir, { recursive: true, force: true })
  }
})
