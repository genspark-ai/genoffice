/**
 * A floating picture takes Word's Tight wrap from the ribbon, and a distance
 * from text and the frame its offset measures from in Size and Position; the
 * picture stays where it is and the saved file says all three (genoffice#3193).
 */
import { test, expect, type Page, type Locator } from '@playwright/test'
import JSZip from 'jszip'
import { mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'
import { docxWith, para, pictureRun, saveFromMenu } from './docs-objects-fixture'

const EMU = 9525
const PICTURE = '.doc-page[contenteditable="true"] img'
const FILLER = 'Text that runs beside the picture and on below it. '.repeat(8)

const ready = (page: Page) =>
  page.waitForFunction(
    () => Boolean((window as unknown as { __aidocs?: { editor?: unknown } }).__aidocs?.editor),
    undefined,
    { timeout: 30_000 },
  )

const control = (page: Page, tip: string) =>
  page.locator(`[data-ribbon-body] button[data-tip="${tip}"]`)

const panel = (page: Page) => page.locator('[data-ribbon-body] [data-rb-panel]')

const wrapOf = (page: Page): Promise<string | null> =>
  page.evaluate(() => {
    type Node = { type: { name: string }; attrs: Record<string, unknown> }
    const editor = (
      window as unknown as {
        __aidocs: { editor: { state: { doc: { descendants(f: (n: Node) => void): void } } } }
      }
    ).__aidocs.editor
    let wrap: string | null = null
    editor.state.doc.descendants((node) => {
      if (node.type.name === 'docInlineImage') wrap = (node.attrs.wrap as string | null) ?? null
    })
    return wrap
  })

/** a control works on the tab that shows it */
const showTab = (dialog: Locator, name: string) =>
  dialog.getByRole('tab', { name, exact: true }).click()

test('a picture is wrapped tight, kept clear of the text and measured from the page', async () => {
  test.setTimeout(180_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-picture-wrap-')))
  const docPath = join(dir, 'wrap.docx')
  writeFileSync(
    docPath,
    await docxWith(
      para('One') +
        `<w:p><w:r><w:t xml:space="preserve">${FILLER}</w:t></w:r>${pictureRun(2, 40, 0, 120, 90)}</w:p>` +
        para('Last'),
    ),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'docs-picture-wrap-options',
    openFile: docPath,
  })
  try {
    const { app } = launched
    const page = await waitForPageWithUrl(app, '://docs/')
    await ready(page)
    const img = page.locator(PICTURE).first()
    await expect(img).toBeVisible({ timeout: 30_000 })
    const left = async () => Math.round((await img.boundingBox())!.x)
    const before = await left()

    await img.click()
    await expect(page.locator('.ribbon-tab.active')).toHaveText('Picture Format')
    await control(page, 'Wrap Text').click()
    await expect(panel(page).locator('button.active')).toHaveText('Square · picture left')
    await panel(page).locator('button', { hasText: 'Tight · picture left' }).click()
    await expect.poll(() => wrapOf(page)).toBe('tight-left')
    await control(page, 'Wrap Text').click()
    await expect(panel(page).locator('button.active')).toHaveText('Tight · picture left')
    await page.keyboard.press('Escape')

    await img.click({ button: 'right' })
    const menu = page.locator('.ctx-menu')
    await menu.waitFor({ timeout: 15_000 })
    await menu.locator('.ctx-item', { hasText: /^Size and Position/ }).click()
    const dialog = page.locator('.size-position-dialog')
    // tight keeps the text away at the side it stands on, as in Word
    await expect(dialog.getByLabel(/^Distance from text: /)).toHaveCount(1)
    const gap = dialog.getByLabel('Distance from text: Right', { exact: true })
    await showTab(dialog, 'Wrap Text')
    await gap.fill('18pt')
    await gap.blur()
    // a float beside the text starts at its anchor line: its vertical frame stays
    await expect(dialog.locator('select[name="frameV"]')).toHaveCount(0)
    const frame = dialog.locator('select[name="frameH"]')
    await expect(frame).toHaveValue('column')
    const horizontal = dialog.locator('input[aria-label="Horizontal"]')
    const columnText = await horizontal.inputValue()
    await showTab(dialog, 'Position')
    await frame.selectOption('page')
    await expect(horizontal).not.toHaveValue(columnText)
    await page.screenshot({ path: test.info().outputPath('size-position-frames.png') })
    await dialog.locator('button.primary').click()
    await expect(dialog).toBeHidden()
    // restated from the page, the picture has not moved
    await expect.poll(left).toBe(before)

    const marginPx = await page
      .locator('.doc-page[contenteditable="true"]')
      .evaluate((el) => parseFloat(getComputedStyle(el.closest('.doc-page')!).paddingLeft))
    await saveFromMenu(app)
    await expect
      .poll(
        async () => {
          const zip = await JSZip.loadAsync(readFileSync(docPath))
          const xml = await zip.file('word/document.xml')!.async('string')
          const x = Number(
            /<wp:positionH relativeFrom="page"><wp:posOffset>(-?\d+)<\/wp:posOffset>/.exec(
              xml,
            )?.[1],
          )
          return [
            /<wp:wrapTight wrapText="bothSides"><wp:wrapPolygon edited="0"><wp:start x="0" y="0"\/>/.test(
              xml,
            ),
            /<wp:wrapSquare/.test(xml),
            /<wp:anchor [^>]*distR="228600"/.test(xml),
            Math.abs(x - (40 + marginPx) * EMU) <= EMU,
          ]
        },
        { timeout: 30_000 },
      )
      .toEqual([true, false, true, true])
  } finally {
    await closeAndSaveVideo(launched, 'docs-picture-wrap-options')
    rmSync(dir, { recursive: true, force: true })
  }
})
